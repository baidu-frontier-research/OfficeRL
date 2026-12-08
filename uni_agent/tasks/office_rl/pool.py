"""Task pools: build them from generation runs, hold out evaluation slices, and write them.

This is the library behind ``examples/office_rl/pool.ipynb``. The notebook holds the parameters
and shows the tables a pool is decided on; everything here is what it calls.

**A pool is one row per task.** How many times a task is rolled out is the run's
``rollout.n`` / ``val_kwargs.n``, not something the pool spells out by repeating rows.

**A task the scorer cannot fully evaluate is not a task.** A rule with no registered evaluator
scores its group 0 without judging the submission while keeping its weight, so such a task can
never reach 1.0 and every rollout spent on it is wasted (:func:`unevaluable_groups`).
"""

from __future__ import annotations

import collections
import datetime
import json
import random
import re
from collections.abc import Iterable, Mapping, Sequence
from pathlib import Path
from typing import Any

from officerl_rules.engine import RULE_REGISTRIES_BY_APP

REPO_ROOT = Path(__file__).resolve().parents[3]

_GOAL_RE = re.compile(r"^(goal:(?:intent|goal)-\d+|goal-\d+)/")


def task_metadata(row: Mapping[str, Any]) -> dict:
    """The task metadata a pool row carries: instance id, app, scoring rules, seed files."""
    return row["extra_info"]["tools_kwargs"]["task"]["metadata"]


def goal_count(metadata: Mapping[str, Any]) -> int:
    """How many goals one task is scored on, read off its scoring rules.

    A rule id is ``goal-N/rule:M`` (or legacy ``goal:intent-N/assertion:M``), so the goals are the
    distinct goal prefixes. A task whose rule ids carry no such prefix counts its rule groups
    instead. Zero when the metadata carries no scoring task at all.
    """
    raw = metadata.get("officerl_rules_task_json")
    if not raw:
        return 0
    task = json.loads(raw) if isinstance(raw, str) else raw
    app = metadata.get("app")
    rules = (task.get("rules") or {}).get(app) or {}
    groups = rules.get("groups") or []
    goals = {
        match.group(1)
        for group in groups
        for rule in group.get("rules") or []
        if (match := _GOAL_RE.match(str(rule.get("id") or "")))
    }
    return len(goals) or len(groups)


def rule_names(metadata: Mapping[str, Any]) -> list[str]:
    """The rules one task is scored on, in the order its groups list them."""
    raw = metadata.get("officerl_rules_task_json")
    task = json.loads(raw) if isinstance(raw, str) else (raw or {})
    rules = (task.get("rules") or {}).get(metadata.get("app")) or {}
    return [rule["name"] for group in rules.get("groups") or [] for rule in group.get("rules") or []]


def read_pool(path: str | Path) -> list[dict]:
    """A pool parquet back as the row dicts :func:`write_pool` takes."""
    import pyarrow.parquet as pq

    return pq.ParquetFile(path).read().to_pylist()


def write_pool(rows: Sequence[Mapping[str, Any]], path: str | Path) -> Path:
    from datasets import Dataset

    if not rows:
        raise ValueError("refusing to write an empty pool")
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    Dataset.from_list(list(rows)).to_parquet(str(path))
    return path


def instance_ids(path: str | Path) -> set[str]:
    """The tasks one existing pool holds."""
    import pandas as pd

    frame = pd.read_parquet(path, columns=["extra_info"])
    return {str(item["tools_kwargs"]["task"]["metadata"]["instance_id"]) for item in frame["extra_info"]}


def unevaluable_groups(metadata: Mapping[str, Any]) -> tuple[int, int]:
    """Return ``(total_groups, groups_with_unknown_rule)`` for ``officerl_rules``."""
    raw = metadata.get("officerl_rules_task_json")
    task = json.loads(raw) if isinstance(raw, str) else (raw or {})
    total = dead = 0
    for app, block in (task.get("rules") or {}).items():
        supported = set(RULE_REGISTRIES_BY_APP.get(app, {}))
        for group in block.get("groups", []):
            total += 1
            dead += any(rule["name"] not in supported for rule in group.get("rules", []))
    return total, dead


def load_tasks(
    generation_roots: Iterable[str | Path],
    *,
    exclude: Iterable[str | Path] = (),
    drop_unevaluable: bool = True,
) -> tuple[dict[int, list[dict]], dict[int, collections.Counter]]:
    """Load generated tasks grouped by goal count, deduplicating across roots (first root wins).

    Excludes IDs present in ``exclude`` pools and, when ``drop_unevaluable`` is set, tasks with
    any rule missing from ``officerl_rules``. Returns ``(by_level, per_level_counts)``.
    """
    from .preprocess import build_rows

    excluded: set[str] = set()
    for path in exclude:
        excluded |= instance_ids(path)
    by_level: dict[int, list[dict]] = collections.defaultdict(list)
    report: dict[int, collections.Counter] = collections.defaultdict(collections.Counter)
    seen: set[str] = set()
    for root in generation_roots:
        for row in build_rows(root):
            metadata = task_metadata(row)
            instance_id = str(metadata["instance_id"])
            level = goal_count(metadata)
            report[level]["generated"] += 1
            if instance_id in excluded:
                report[level]["in an excluded pool"] += 1
                continue
            if instance_id in seen:
                report[level]["duplicate"] += 1
                continue
            if drop_unevaluable and unevaluable_groups(metadata)[1]:
                report[level]["unevaluable rule"] += 1
                continue
            seen.add(instance_id)
            by_level[level].append(row)
            report[level]["kept"] += 1
    return dict(by_level), dict(report)


def select(
    by_level: Mapping[int, Sequence[dict]],
    *,
    tasks: Mapping[int, int] | None = None,
    seed: int = 0,
) -> tuple[list[dict], dict[int, dict[str, int]]]:
    """The pool's rows, one per task in a seeded random order, and what each goal count put in.

    ``tasks`` caps how many tasks a goal count contributes, drawn at random; 0 leaves a level out
    and a level it does not name is taken whole.
    """
    tasks = tasks or {}
    rng = random.Random(seed)
    chosen: list[dict] = []
    summary: dict[int, dict[str, int]] = {}
    for level, rows in sorted(by_level.items()):
        rows = sorted(rows, key=lambda row: task_metadata(row)["instance_id"])
        rng.shuffle(rows)
        available = len(rows)
        if level in tasks:
            rows = rows[: max(0, tasks[level])]
        summary[level] = {"available": available, "tasks": len(rows)}
        chosen.extend(rows)
    rng.shuffle(chosen)
    return chosen, summary


def pick_by_share(
    rows: Sequence[dict],
    count: int,
    shares: Mapping[str, float],
    group_of: Mapping[str, str],
    *,
    rng: random.Random,
) -> list[dict]:
    """``count`` single-goal rows whose rule groups follow ``shares``, as near as the rows allow.

    Each group's share of ``count`` is rounded by largest remainder and filled at random from the
    rows scored on a rule of that group; a group with too few rows gives what it has and the rest
    is spread again over the groups that still have rows, in proportion to their shares. A goal
    may assert its rule more than once; a row belongs to a group when every rule it is scored on
    does, and a row whose rules are in no weighted group is never picked.
    """
    pools: dict[str, list[dict]] = collections.defaultdict(list)
    for row in sorted(rows, key=lambda row: task_metadata(row)["instance_id"]):
        groups = {group_of.get(name) for name in rule_names(task_metadata(row))}
        group = groups.pop() if len(groups) == 1 else None
        if group is not None and shares.get(group, 0) > 0:
            pools[group].append(row)
    for group_rows in pools.values():
        rng.shuffle(group_rows)
    taken = collections.Counter()
    remaining = count
    while remaining > 0:
        active = {g: shares[g] for g in pools if taken[g] < len(pools[g])}
        if not active:
            break
        total = sum(active.values())
        exact = {g: remaining * share / total for g, share in active.items()}
        grant = {g: int(value) for g, value in exact.items()}
        for g in sorted(active, key=lambda g: exact[g] - grant[g], reverse=True)[: remaining - sum(grant.values())]:
            grant[g] += 1
        for g, extra in grant.items():
            extra = min(extra, len(pools[g]) - taken[g])
            taken[g] += extra
            remaining -= extra
    return [row for g, group_rows in sorted(pools.items()) for row in group_rows[: taken[g]]]


def select_by_app(
    by_level: Mapping[int, Sequence[dict]],
    quotas: Mapping[tuple[str, int], int],
    *,
    shares: Mapping[str, Mapping[str, float]] | None = None,
    group_of: Mapping[str, str] | None = None,
    seed: int = 0,
) -> tuple[list[dict], dict[str, dict[str, int]]]:
    """The pool's rows, ``quotas[(app, goals)]`` per app and goal count, in a seeded random order.

    A single-goal quota is picked by rule group (:func:`pick_by_share`) when ``shares`` gives
    that app's group shares and ``group_of`` maps each rule to its group; every other quota is
    drawn at random. An (app, goals) pair ``quotas`` does not name contributes nothing.
    """
    rng = random.Random(seed)
    chosen: list[dict] = []
    summary: dict[str, dict[str, int]] = {}
    for (app, level), wanted in sorted(quotas.items()):
        rows = sorted(
            (row for row in by_level.get(level, ()) if task_metadata(row).get("app") == app),
            key=lambda row: task_metadata(row)["instance_id"],
        )
        if level == 1 and shares is not None and group_of is not None and app in shares:
            picked = pick_by_share(rows, wanted, shares[app], group_of, rng=rng)
        else:
            rng.shuffle(rows)
            picked = rows[: max(0, wanted)]
        summary[f"{app}/{level}"] = {"available": len(rows), "wanted": wanted, "tasks": len(picked)}
        chosen.extend(picked)
    rng.shuffle(chosen)
    return chosen, summary


def hold_out(
    by_level: Mapping[int, Sequence[dict]],
    tasks: Mapping[int, int],
    *,
    seed: int = 0,
) -> tuple[dict[int, list[dict]], dict[int, list[dict]]]:
    """Take ``tasks[level]`` tasks per goal count out, at random: (held out, the rest).

    Cut before the training pool is selected, so the held-out slice and the pool cannot share a
    task whatever the pool's budgets turn out to be.
    """
    rng = random.Random(seed)
    held: dict[int, list[dict]] = {}
    rest: dict[int, list[dict]] = {}
    for level, rows in sorted(by_level.items()):
        rows = sorted(rows, key=lambda row: task_metadata(row)["instance_id"])
        rng.shuffle(rows)
        count = max(0, tasks.get(level, 0))
        if count:
            held[level] = rows[:count]
        if rows[count:]:
            rest[level] = rows[count:]
    return held, rest


def pool_path(stage: str, rows: Sequence[Mapping[str, Any]], *, date: str | None = None) -> Path:
    """``data/<stage>_<rows>_<goals>goal_<date>.parquet``, as ``configs/README.md`` names pools."""
    levels = sorted({goal_count(task_metadata(row)) for row in rows})
    goals = "-".join(str(level) for level in levels)
    date = date or datetime.date.today().strftime("%Y%m%d")
    return REPO_ROOT / "data" / f"{stage}_{len(rows)}_{goals}goal_{date}.parquet"


def point_config(config: str | Path, pool: str | Path, *, keys: Sequence[str] = ("train_files",)) -> str:
    """Point the ``data`` keys named in ``keys`` of a config at a pool, and return the path written.

    An RL arm trains on the pool and validates on a fixed evaluation pool, so the default repoints
    ``train_files`` alone; a ``val_only`` config reads both keys from one pool.
    """
    config = Path(config)
    resolved = Path(pool).resolve()
    if not resolved.is_relative_to(REPO_ROOT / "data"):
        raise ValueError(f"{resolved} is not under {REPO_ROOT / 'data'}, and a config names its pool from there")
    relative = resolved.relative_to(REPO_ROOT)
    line = re.compile(
        rf"^(\s*(?:{'|'.join(map(re.escape, keys))}):\s*)\$\{{oc\.env:REPO_ROOT\}}/data/\S+\.parquet\s*$", re.M
    )
    text = config.read_text(encoding="utf-8")
    updated, count = line.subn(lambda match: f"{match.group(1)}${{oc.env:REPO_ROOT}}/{relative}", text)
    if count != len(keys):
        raise ValueError(f"{config}: expected one line each for {list(keys)} to repoint, found {count}")
    config.write_text(updated, encoding="utf-8")
    return str(relative)
