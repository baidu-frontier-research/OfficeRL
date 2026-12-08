"""Getting bytes in and out of a sandbox, now that both directions ride the session.

Driven against a plain local `bash` through the `_session_argv` seam, so the framing is
exercised for real -- a heredoc that has to survive arbitrary bytes, and a base64 read that
has to survive arbitrary bytes coming back through a line-oriented protocol -- without a
daemon. What changes under `docker exec` is only which bash is on the other end.
"""

from __future__ import annotations

import asyncio
import os

import pytest

from uni_agent.sandbox.docker import DockerSandbox, _DockerShell


@pytest.fixture
def sandbox(monkeypatch) -> DockerSandbox:
    """A sandbox whose session is this host's bash."""
    monkeypatch.setattr(
        _DockerShell, "_session_argv", lambda self: ["bash", "--noprofile", "--norc"]
    )
    box = DockerSandbox(image="example:local")
    box._container_name = "agent-test"
    return box


def _run(sandbox: DockerSandbox, coro_factory):
    async def go():
        try:
            return await coro_factory()
        finally:
            if sandbox._session is not None:
                await sandbox._session.close()

    return asyncio.run(go())


def test_a_payload_far_past_max_arg_strlen_goes_through(sandbox, tmp_path):
    """The old nsenter path put the payload on stdin to get past `MAX_ARG_STRLEN`, which a
    base64 argv meets at 128KiB. A heredoc has the same property for a different reason:
    bash reads it as input, not as a command line, so there is no limit of its own to meet.
    """
    payload = os.urandom(256 * 1024)
    target = tmp_path / "deep" / "payload.bin"

    _run(sandbox, lambda: sandbox.write_file(str(target), payload))

    assert target.read_bytes() == payload  # and its parent was created on the way


def test_content_that_looks_like_shell_is_still_content(sandbox, tmp_path):
    """Nothing in the payload reaches the shell as syntax: it is base64 by the time it is
    in the command, and the terminator cannot occur in base64's alphabet."""
    payload = b"$(rm -rf /) `id` '\"\\n__UNI_AGENT_B64__\\n\\x00\\xff"
    target = tmp_path / "quoted.txt"

    _run(sandbox, lambda: sandbox.write_file(str(target), payload))

    assert target.read_bytes() == payload


def test_a_path_that_needs_quoting_is_quoted(sandbox, tmp_path):
    target = tmp_path / "a dir with spaces" / "file'with'quotes.txt"
    target.parent.mkdir()

    _run(sandbox, lambda: sandbox.write_file(str(target), b"ok"))

    assert target.read_bytes() == b"ok"


def test_a_read_brings_arbitrary_bytes_back(sandbox, tmp_path):
    """The read side is the base class's `base64` over exec, which now means over the
    session: binary survives a channel that is lines of text."""
    payload = os.urandom(64 * 1024)
    source = tmp_path / "source.bin"
    source.write_bytes(payload)

    assert _run(sandbox, lambda: sandbox.read_file(str(source))) == payload


def test_a_download_lands_on_the_host(sandbox, tmp_path):
    payload = b"\x00\xff round \n trip"
    source = tmp_path / "source.bin"
    source.write_bytes(payload)
    destination = tmp_path / "nested" / "destination.bin"

    _run(sandbox, lambda: sandbox.download_file(str(source), destination))

    assert destination.read_bytes() == payload


def test_write_file_reports_a_failed_transfer(sandbox, tmp_path):
    """A write that cannot land has to raise rather than be lost: the seed documents an
    episode never received are worth more as an error than as an empty workspace."""
    blocked = tmp_path / "blocked"
    blocked.write_text("i am a file, not a directory")

    with pytest.raises(RuntimeError, match="write_file"):
        _run(sandbox, lambda: sandbox.write_file(str(blocked / "child.txt"), b"x"))


def test_a_directory_lands_under_the_target_with_its_tree(sandbox, tmp_path):
    """`upload` of a directory ships one archive and unpacks it in place, without restoring the
    host's owners: the host's uids mean nothing in the sandbox, and under `--cap-drop=ALL` root
    cannot give them out, which used to fail the whole extraction."""
    source = tmp_path / "bundle"
    (source / "pkg" / "scripts").mkdir(parents=True)
    (source / "pkg" / "README.md").write_text("---\nname: pkg\n---\n")
    (source / "pkg" / "scripts" / "recalc.py").write_text("print('ok')\n")
    target = tmp_path / "home" / "app" / "bundle"

    _run(sandbox, lambda: sandbox.upload(source, str(target)))

    assert (target / "pkg" / "README.md").read_text() == "---\nname: pkg\n---\n"
    assert (target / "pkg" / "scripts" / "recalc.py").read_text() == "print('ok')\n"
