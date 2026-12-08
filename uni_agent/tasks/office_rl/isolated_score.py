"""Run ``officerl_rules`` in a child process so a wall-clock deadline can kill it.

Log records from the child are streamed over stderr with a record separator and re-emitted
in the calling thread under their original logger names and timestamps.
"""

from __future__ import annotations

import json
import logging
import os
import pickle
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

from officerl_rules.osworld_metric import score_office_rules as _score_office_rules

logger = logging.getLogger(__name__)

#: Opens every line on the child's stderr that carries a log record; anything else there is passed on.
_RECORD = "\x1e"
#: The record attributes the parent's formatter and handlers read.
_RECORD_FIELDS = (
    "name",
    "levelno",
    "levelname",
    "created",
    "msecs",
    "pathname",
    "filename",
    "module",
    "lineno",
    "funcName",
    "exc_text",
    "stack_info",
)
#: The directory that holds the ``uni_agent`` package. A Ray worker imports it from its working
#: directory, which is on its ``sys.path`` but not in the environment a child inherits.
_IMPORT_ROOT = str(Path(__file__).resolve().parents[3])


class ScoringTimeout(Exception):
    """The deadline passed before the scorer returned. The call was killed, or never started."""


def score_office_rules(deadline: float | None, result: str | Path, **options: Any) -> float:
    """Call ``officerl_rules.osworld_metric.score_office_rules`` bounded by monotonic ``deadline``.

    Runs in-process when ``deadline`` is None; otherwise runs in a killable child process and
    raises :class:`ScoringTimeout` on expiry or ``RuntimeError`` on non-zero exit.
    """
    if deadline is None:
        return _score_office_rules(result, **options)
    remaining = deadline - time.monotonic()
    if remaining <= 0:
        raise ScoringTimeout("the episode's scoring budget was spent before this call")
    try:
        completed = subprocess.run(
            [sys.executable, "-m", __name__],
            input=pickle.dumps((result, options)),
            capture_output=True,
            timeout=remaining,
            env=_child_env(),
            check=False,
        )
    except subprocess.TimeoutExpired as expired:
        _relay(expired.stderr)
        raise ScoringTimeout(
            f"the scorer was still running when the episode's budget ran out "
            f"({expired.timeout:.1f}s left for this call) and was killed"
        ) from None
    other = _relay(completed.stderr)
    if completed.returncode != 0:
        tail = "\n".join(other[-20:])
        raise RuntimeError(f"officerl_rules child exited with status {completed.returncode}:\n{tail}")
    return pickle.loads(completed.stdout)


def _child_env() -> dict[str, str]:
    """This process's environment, with ``uni_agent`` importable the way it is here."""
    env = dict(os.environ)
    env["PYTHONPATH"] = os.pathsep.join(filter(None, [_IMPORT_ROOT, env.get("PYTHONPATH")]))
    return env


def _relay(stderr: bytes | None) -> list[str]:
    """Re-emit the child's log records in this thread; pass any other line on to this stderr.

    Returns those other lines, for the error raised when the child fails.
    """
    other = []
    # `split`, not `splitlines`: that one also breaks at the record separator each record opens with.
    for line in (stderr or b"").decode("utf-8", "replace").split("\n"):
        if not line:
            continue
        if line.startswith(_RECORD):
            fields = json.loads(line[len(_RECORD) :])
            target = logging.getLogger(fields["name"])
            if target.isEnabledFor(fields["levelno"]):
                target.handle(logging.makeLogRecord(fields))
        else:
            other.append(line)
            print(line, file=sys.stderr)
    return other


class _RecordWriter(logging.Handler):
    """Child side: write each record to stderr as one line, flushed, so a kill loses none of them."""

    def emit(self, record: logging.LogRecord) -> None:
        try:
            fields = {field: getattr(record, field) for field in _RECORD_FIELDS}
            fields["msg"] = record.getMessage()
            fields["args"] = None
            if record.exc_info and not fields["exc_text"]:
                fields["exc_text"] = logging.Formatter().formatException(record.exc_info)
            sys.stderr.write(_RECORD + json.dumps(fields) + "\n")
            sys.stderr.flush()
        except Exception:
            self.handleError(record)


def _main() -> None:
    """Child side: read one call from stdin, score it, and write the score to stdout."""
    scores = os.fdopen(os.dup(1), "wb")
    # Anything the scorer prints goes to stderr, so stdout carries the score alone.
    os.dup2(2, 1)
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    root.addHandler(_RecordWriter())
    result, options = pickle.load(sys.stdin.buffer)
    score = float(_score_office_rules(result, **options))
    scores.write(pickle.dumps(score))
    scores.flush()


if __name__ == "__main__":
    _main()
