"""Rows of an ``external_bench`` pool, shared by the per-benchmark builders.

A row carries only what the rollout needs: the user message, the input files and the paths to read
back. The golden files and the scoring rules stay in the benchmark's own checkout, which the
scorer reads directly; a pool built here cannot score anything.
"""

from __future__ import annotations

import base64
import hashlib
import os
from pathlib import Path
from typing import Any


def make_row(
    *,
    benchmark: str,
    instance_id: str,
    user_message: str,
    seed_files: dict[str, bytes],
    collect: list[str],
    host_files: dict[str, str | Path] | None = None,
    **extra: Any,
) -> dict:
    """One parquet row. ``seed_files`` maps an absolute sandbox path to the bytes written there;
    ``collect`` lists the absolute sandbox paths read back when the agent is done. ``extra`` lands
    in the metadata for the scorer's reports and is not read by the task.

    ``host_files`` maps a sandbox path to a file on shared storage that the task reads when the
    episode starts, instead of carrying its bytes in the row -- for inputs large enough that ten
    tasks over one deck would put the deck in the pool ten times. Its digest goes into the row, and
    the task refuses to start from a file that no longer matches it. A file inside the repository
    -- the benchmark checkouts under ``third_party/`` -- is recorded relative to it, so a pool built
    on one machine still finds its inputs on another that keeps the repository at another path.
    """
    seeds = [
        {"path": path, "content_b64": base64.b64encode(content).decode("ascii")} for path, content in seed_files.items()
    ]
    repo_root = Path(os.environ.get("REPO_ROOT") or Path(__file__).resolve().parents[3]).resolve()
    for path, host_path in (host_files or {}).items():
        host_path = Path(host_path).resolve()
        digest = hashlib.sha256(host_path.read_bytes()).hexdigest()
        stored = host_path.relative_to(repo_root) if host_path.is_relative_to(repo_root) else host_path
        seeds.append({"path": path, "host_path": str(stored), "sha256": digest})
    metadata = {
        "benchmark": benchmark,
        "instance_id": str(instance_id),
        "seed_files": seeds,
        "collect": list(collect),
        **extra,
    }
    prompt = [{"role": "user", "content": user_message}]
    return {
        "data_source": benchmark,
        "prompt": prompt,
        "extra_info": {"tools_kwargs": {"task": {"name": "external_bench", "prompt": prompt, "metadata": metadata}}},
    }


def write(rows: list[dict], path: str | Path) -> Path:
    """Write a pool the way `office_rl.preprocess` does, so the same dataset loader reads both."""
    import datasets

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    datasets.Dataset.from_list(rows).to_parquet(str(path))
    return path
