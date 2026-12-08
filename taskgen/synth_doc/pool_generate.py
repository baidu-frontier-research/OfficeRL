"""Generate the tasks of the RL pool on synthetic initial documents: every app and goal count in one process.

The RL pool wants fixed task counts per app and goal count (``POOL``), and every one of them is
generated afresh here, single-goal tasks included: each goal draws a rule group by the weights in
rule_weights.yaml and then a rule inside it, and each task is verified by the scorer as it stands
now. Tasks picked from earlier runs would follow whatever those runs sampled and be verified by
whatever scorer they ran under, which no longer holds them to the same rules.

Why one process rather than one ``rl`` run per bucket: a run keeps its workers busy until near
its target and then drains, and a drain is as long as the slowest task still running. Nine runs
back to back pay that drain nine times; here every bucket shares one queue, so a worker freed by
a finished bucket takes the next task of another and the batch drains once, at the end. Three
further choices shorten that single drain:

* Longer tasks are handed out first -- by goal count, most goals first -- so what is still running
  at the end is the short work.
* A bucket stops taking workers once the tasks it has kept plus the ones in flight, discounted by
  the success rate it has shown so far, would reach its target. Waiting for a late failure before
  replacing it is what leaves one replacement task running alone at the end of a run; launching
  the expected replacement early costs at most a few surplus tasks, which the pool notebook
  simply does not pick.
* Once every bucket has its tasks the batch stops rather than waiting on what is still running:
  closing the Agent backend fails their next turn, so they end as ordinary failed tasks within
  minutes. ``--wait-for-stragglers`` waits for them instead, for their surplus.

Separate taskgen.core processes are not an alternative: runs started side by side share one Codex
home and have failed at their first turn.

The Generator and the Auditor run on the Codex SDK by default; ``--provider claude`` runs them on
the Claude Agent SDK instead, each configured under its own key in ``--config``.

Outputs land in one ordinary run directory (``.runtime/taskgen/rlpool_<time>`` in the repository),
laid out like any other run. A relaunch counts what earlier ``rlpool_*`` runs already produced toward each bucket, so an
interrupted batch resumes by starting the script again.

    python -m taskgen.synth_doc.pool_generate --dry-run   # print the plan only
    python -m taskgen.synth_doc.pool_generate             # generate; rerun to resume
"""

from __future__ import annotations

import argparse
import collections
import json
import logging
import random
import sys
import time
import uuid
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from datetime import datetime
from pathlib import Path

from taskgen.core.agents.base import ConversationStartError
from taskgen.core.agents.claude import ClaudeBackend
from taskgen.core.agents.codex import CodexBackend
from taskgen.core.config import CodexApiKeyAuth, load_config
from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog
from taskgen.core.schema import atomic_write_json
from taskgen.core.workflow.rule_selection import load_group_weights, sample_rules

from .generate_task import generate_task

PACKAGE_ROOT = Path(__file__).resolve().parent
#: Run directories, tens of GB each, kept out of the packages in the repository's gitignored .runtime/.
RUNS_ROOT = PACKAGE_ROOT.parent.parent / ".runtime" / "taskgen"
CONFIG_FILE = PACKAGE_ROOT.parent / "core" / "config.json"
PERSONAS_FILE = PACKAGE_ROOT / "personas.jsonl"
RULE_WEIGHTS_FILE = PACKAGE_ROOT.parent / "core" / "rule_weights.yaml"

#: Tasks per app and goal count the RL pool is built from (``QUOTAS`` in the pool notebook).
POOL = {
    "Excel": {1: 300, 2: 200, 4: 100, 6: 100},
    "PPT": {1: 300, 2: 200, 4: 100, 6: 100},
    "Word": {1: 300, 2: 200, 4: 100, 6: 100},
}
RUN_PREFIX = "rlpool_"
# Success-rate estimate a bucket starts from, and the range it is kept in, for early launching.
PRIOR_KEPT, PRIOR_TRIED = 8, 10
MIN_RATE, MAX_RATE = 0.5, 0.95
LOG_FORMAT = logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s", datefmt="%Y-%m-%d %H:%M:%S")


def wants_more(bucket: dict) -> bool:
    """Whether a bucket takes another worker: what it kept plus what is in flight, discounted by its
    success rate so far, is short of its target."""
    rate = min(
        MAX_RATE, max(MIN_RATE, (bucket["kept"] + PRIOR_KEPT) / (bucket["kept"] + bucket["failed"] + PRIOR_TRIED))
    )
    return bucket["kept"] + rate * bucket["in_flight"] < bucket["target"]


def make_backend(provider: str, config_path: Path, run_dir: Path, debug: bool):
    """The Agent backend ``provider`` names. Claude's turn cap comes from its config; a Codex turn has none.

    The keys sit in the config files, so the one in use and the config*.json beside it are on the
    backend's deny-read list: no agent command may read them.
    """
    config = load_config(config_path)
    secret_files = tuple(sorted({config_path.resolve(), *config_path.resolve().parent.glob("config*.json")}))

    if provider == "claude":
        settings = config.claude
        return ClaudeBackend(
            anthropic_base_url=settings.base_url,
            anthropic_auth_token=settings.auth_token.get_secret_value(),
            model=settings.model,
            effort=settings.effort,
            request_timeout=settings.request_timeout,
            max_retries=settings.max_retries,
            max_turns=settings.max_turns,
            debug_llm_io=debug,
            runtime_root=run_dir,
            secret_files=secret_files,
        )

    settings, auth = config.codex, config.codex.auth
    if isinstance(auth, CodexApiKeyAuth):
        auth_kwargs = {
            "auth_mode": "api_key",
            "api_key": auth.api_key.get_secret_value(),
            "base_url": auth.base_url,
            "account_home": None,
            "credential_store": "auto",
        }
    else:
        auth_kwargs = {
            "auth_mode": "chatgpt",
            "api_key": None,
            "base_url": None,
            "account_home": auth.account_home,
            "credential_store": auth.credential_store,
        }
    return CodexBackend(
        **auth_kwargs,
        model=settings.model,
        reasoning_effort=settings.reasoning_effort,
        stream_idle_timeout_ms=settings.stream_idle_timeout_ms,
        max_retries=settings.max_retries,
        app_server_cpus=settings.app_server_cpus,
        debug_llm_io=debug,
        runtime_root=run_dir,
        secret_files=secret_files,
    )


def run_task(backend, selection, persona: str, index: int, run_dir: Path) -> str:
    """Generate one task with its log in logs/<task>/run.log: ``kept``, or ``failed`` -- logged
    there, ending only this task -- or ``unstarted`` when the backend could not start the task's
    first conversation, so no turn ran."""
    task_id = selection.task_id
    log_path = run_dir / "logs" / task_id / "run.log"
    log_path.parent.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger(f"taskgen.core.task.{task_id}")
    handler = logging.FileHandler(log_path, mode="a", encoding="utf-8", errors="backslashreplace")
    handler.setFormatter(LOG_FORMAT)
    logger.addHandler(handler)

    try:
        logger.info(
            "Task started | index=%s | id=%s | app=%s | rules=%s",
            index,
            task_id,
            selection.app,
            ", ".join(selection.selected_rule_names),
        )
        generate_task(backend, selection, persona, index, run_dir, logger)
        logger.info("Task completed | id=%s", task_id)
        return "kept"
    except Exception as exc:
        logger.exception("Task failed | id=%s | %s: %s", task_id, type(exc).__name__, exc)
        unstarted = (
            isinstance(exc, ConversationStartError) and not (run_dir / "audit" / task_id / "plan.json").is_file()
        )
        return "unstarted" if unstarted else "failed"
    finally:
        logger.removeHandler(handler)
        handler.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument(
        "--provider",
        choices=("codex", "claude"),
        default="codex",
        help="the Agent SDK the Generator and the Auditor run on",
    )
    parser.add_argument("--workers", type=int, default=60)
    parser.add_argument(
        "--ramp-seconds",
        type=float,
        default=0,
        help="spread worker launches over this many seconds: a new task starts at most once every ramp/workers seconds",
    )
    parser.add_argument("--dry-run", action="store_true", help="print the plan and exit")
    parser.add_argument("--config", type=Path, default=CONFIG_FILE)
    parser.add_argument("--debug", action="store_true", help="log every Agent message and every LibreOffice call")
    parser.add_argument(
        "--wait-for-stragglers",
        action="store_true",
        help="once every bucket is met, wait for the tasks still running instead of stopping them",
    )
    args = parser.parse_args(argv)

    logger = logging.getLogger("taskgen.core")
    logger.setLevel(logging.DEBUG if args.debug else logging.INFO)
    logger.propagate = False
    handler = logging.StreamHandler(sys.stdout)
    handler.setFormatter(LOG_FORMAT)
    handler.setLevel(logging.INFO)  # the console is the run's digest; a task's run.log keeps every debug record
    logger.addHandler(handler)

    # 1. The buckets: each app and goal count's target, less what earlier runs of the pool published.
    catalog = load_rule_contract_catalog()
    weights = load_group_weights(RULE_WEIGHTS_FILE, catalog)

    produced = collections.Counter()
    for run in RUNS_ROOT.glob(f"{RUN_PREFIX}*"):
        for task_file in (run / "generated_tasks").glob("*.json"):
            record = json.loads((run / "audit" / task_file.stem / "selected_rules.json").read_text(encoding="utf-8"))
            produced[(record["app"], len(record["selected_rule_names"]))] += 1

    buckets = [
        {
            "name": f"{app}-{goals}g",
            "app": app,
            "goals": goals,
            "target": target - produced[(app, goals)],
            "kept": 0,
            "failed": 0,
            "unstarted": 0,
            "in_flight": 0,
            "launched": 0,
        }
        for app, targets in POOL.items()
        for goals, target in targets.items()
        if target > produced[(app, goals)]
    ]

    for bucket in sorted(buckets, key=lambda b: (b["app"], -b["goals"])):
        logger.info("Bucket | %s | target=%s", bucket["name"], bucket["target"])
    logger.info(
        "Plan | %s bucket(s) | %s task(s) | %s from earlier %s runs",
        len(buckets),
        sum(b["target"] for b in buckets),
        sum(produced.values()),
        RUN_PREFIX,
    )

    if args.dry_run or not buckets:
        return 0

    # 2. The run directory and the Agent backend.
    run_dir = RUNS_ROOT / f"{RUN_PREFIX}{datetime.now():%Y%m%d-%H%M}"
    run_dir.mkdir(parents=True, exist_ok=True)
    run_log = logging.FileHandler(run_dir / "run.log", mode="a", encoding="utf-8", errors="backslashreplace")
    run_log.setFormatter(LOG_FORMAT)
    run_log.setLevel(logging.INFO)  # the console's digest, persisted beside run.json
    logger.addHandler(run_log)
    backend = make_backend(args.provider, args.config, run_dir, args.debug)

    manifest = {
        "command": " ".join(sys.argv),
        "started_at": datetime.now().isoformat(timespec="seconds"),
        "finished_at": None,
        "provider": backend.provider,
        "model": backend.model,
        "workers": args.workers,
        "ramp_seconds": args.ramp_seconds,
        "rule_weights": {"file": str(RULE_WEIGHTS_FILE), "weights": weights},
        "buckets": {},
    }
    logger.info("Run started | directory=%s | workers=%s", run_dir, args.workers)

    # 3. Hand out tasks until every bucket is met: from the bucket with the most goals, then the one
    #    furthest from its target, each task with the next persona of a shuffled list. The manifest
    #    records every bucket after each task that ends.
    if not PERSONAS_FILE.is_file():
        raise FileNotFoundError(
            f"Missing {PERSONAS_FILE}. Download PersonaHub personas first (see README.md), e.g.:\n"
            "  hf download proj-persona/PersonaHub persona.jsonl --repo-type dataset --local-dir taskgen/synth_doc\n"
            "  mv taskgen/synth_doc/persona.jsonl taskgen/synth_doc/personas.jsonl"
        )
    personas = [
        json.loads(line)["persona"].strip()
        for line in PERSONAS_FILE.read_text(encoding="utf-8").split("\n")
        if line.strip()
    ]
    random.shuffle(personas)

    in_flight, index = {}, 0
    next_launch, launch_interval = time.monotonic(), args.ramp_seconds / max(1, args.workers)
    try:
        with ThreadPoolExecutor(max_workers=args.workers, thread_name_prefix="taskgen-task") as executor:
            while True:
                while len(in_flight) < args.workers and any(wants_more(b) for b in buckets):
                    bucket = max(
                        (b for b in buckets if wants_more(b)),
                        key=lambda b: (b["goals"], b["target"] - b["kept"] - b["in_flight"]),
                    )
                    index += 1
                    selection = sample_rules(
                        catalog,
                        app=bucket["app"],
                        task_id=str(uuid.uuid4()),
                        task_goals=bucket["goals"],
                        group_weights=weights,
                    )
                    bucket["launched"] += 1
                    bucket["in_flight"] += 1
                    if (delay := next_launch - time.monotonic()) > 0:  # one sandbox starts per launch interval
                        time.sleep(delay)
                    next_launch = time.monotonic() + launch_interval
                    in_flight[
                        executor.submit(
                            run_task, backend, selection, personas[(index - 1) % len(personas)], index, run_dir
                        )
                    ] = bucket

                if not in_flight:
                    break
                if not args.wait_for_stragglers and all(b["kept"] >= b["target"] for b in buckets):
                    logger.info("Every bucket is met | stopping %s task(s) still running", len(in_flight))
                    backend.close()
                    wait(in_flight)
                    break

                done, _ = wait(in_flight, return_when=FIRST_COMPLETED)
                for future in done:
                    bucket = in_flight.pop(future)
                    bucket["in_flight"] -= 1
                    bucket[future.result()] += 1

                logger.info(
                    "Progress | kept=%s/%s | failed=%s | unstarted=%s | in_flight=%s | open buckets=%s",
                    sum(min(b["kept"], b["target"]) for b in buckets),
                    sum(b["target"] for b in buckets),
                    sum(b["failed"] for b in buckets),
                    sum(b["unstarted"] for b in buckets),
                    len(in_flight),
                    sum(wants_more(b) for b in buckets),
                )
                manifest["buckets"] = {
                    b["name"]: {
                        key: b[key] for key in ("app", "goals", "target", "kept", "failed", "unstarted", "launched")
                    }
                    for b in buckets
                }
                atomic_write_json(run_dir / "run.json", manifest)
    finally:
        backend.close()

    # 4. The run's end: the loop ends only once every bucket is met, and the manifest it wrote after the last task that
    #    ended gains its end time.
    manifest["finished_at"] = datetime.now().isoformat(timespec="seconds")
    atomic_write_json(run_dir / "run.json", manifest)
    logger.info(
        "Run completed | kept=%s | failed=%s | unstarted=%s",
        sum(b["kept"] for b in buckets),
        sum(b["failed"] for b in buckets),
        sum(b["unstarted"] for b in buckets),
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
