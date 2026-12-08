"""Score an external_bench OfficeVal run with OmegaUse-OfficeVal's own verifiers.

    ./score.sh <run_dir>            # .runtime/external_bench/officeval/<run>

The official CLI takes one ZIP holding ``officeval_001/`` .. ``officeval_100/``, validates it, asks for
confirmation on the terminal, and runs each verifier in a subprocess of its own. This driver builds
that submission tree from the episodes, one per rollout slot, and calls the pieces the CLI's batch
runner calls, from the checkout and unchanged; only the terminal prompt is left out:

* ``core.document_validator.validate_documents``: a directory that is empty or holds no supported
  document, and a missing one, take the runner's dimension-one failure
  (``core.batch_runner._build_dim1_format_failure_result``) without entering the verifier.
* ``core.worker.run_verifier`` for the rest, with Office COM off: the COM-required verifiers
  (``core.config.COM_REQUIRED_VERIFIER_IDS``) come back ``skipped``, as on any machine but Windows
  with Office installed.

The tree is ``score/submissions/r<slot>/officeval_<NNN>/``, holding the files the episode handed back
at their paths under ``/workspace`` -- what the official runner archives -- each with the
modification time the agent left it, since a verifier picks the newest of several candidates.

Completion is the official one (``docs/result-format.md``): 0 when dimension one fails, otherwise
``max(0, total_score) / max_score``. A task with no episode in a slot, an error and a timeout all
score 0 and are counted. Two denominators, both reported: ``scorable``, the verifiers that ran here,
and ``all``, every verifier, a skipped one scoring 0.

Beside the score, what no work earns: the task inputs, untouched, are submitted the same way
(``score/submissions/inputs/``), and the tasks they already score on are listed under ``sanity``.
The runner never submits an untouched input, but an agent that re-saves one unchanged does.
"""

from __future__ import annotations

import argparse
import collections
import concurrent.futures
import datetime
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

from tqdm import tqdm

#: The checkout pinned as a submodule.
OFFICEVAL = Path(__file__).resolve().parents[4] / "third_party/OmegaUse-OfficeVal"
WORKSPACE = "workspace"
#: Programs a verifier uses when it finds them and does without otherwise; which were there is reported.
OPTIONAL_TOOLS = ("ffmpeg", "ffprobe", "tesseract")

sys.path.insert(0, str(OFFICEVAL))
from core import config as cfg  # noqa: E402 -- the official modules, unmodified
from core.batch_runner import _build_dim1_format_failure_result  # noqa: E402
from core.document_validator import validate_documents  # noqa: E402
from core.result_store import build_system_result  # noqa: E402
from core.verifier_registry import build_registry  # noqa: E402
from core.worker import run_verifier  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("run_dir", type=Path)
    parser.add_argument("--workers", type=int, default=8, help="verifier subprocesses run at once")
    parser.add_argument("--timeout-seconds", type=int, default=cfg.DEFAULT_TASK_TIMEOUT_SECONDS)
    parser.add_argument("--dataset", type=Path, default=None,
                        help="the dataset snapshot the pool was built from; default: what the episodes recorded")
    args = parser.parse_args()

    run_dir = args.run_dir.resolve()
    run = json.loads((run_dir / "run.json").read_text())
    cfg.validate_config()
    registry = build_registry()
    tasks = _task_metadata()
    ids = sorted(registry.ids())
    score_dir = run_dir / "score"
    if score_dir.exists():
        shutil.rmtree(score_dir)

    episodes = _episodes(run_dir, ids)
    slots = _assign_slots(episodes)
    for slot, by_id in slots.items():
        for id_, episode in by_id.items():
            _stage(episode, score_dir / "submissions" / f"r{slot}" / cfg.dir_name(id_))
    dataset = args.dataset or _dataset(episodes)
    if dataset is not None:
        _stage_inputs(dataset, ids, score_dir / "submissions" / "inputs")

    jobs = []
    for slot in [*sorted(slots), *(["inputs"] if dataset is not None else [])]:
        submission = score_dir / "submissions" / (slot if slot == "inputs" else f"r{slot}")
        submission.mkdir(parents=True, exist_ok=True)
        empty = {
            issue.id_
            for issue in validate_documents(submission)
            if issue.id_ is not None and issue.code in {"DIR_EMPTY", "NO_VALID_DOC"}
        }
        for id_ in ids:
            jobs.append((slot, id_, submission / cfg.dir_name(id_), id_ in empty))

    def score(job: tuple[int | str, str, Path, bool]) -> tuple[int | str, str, dict]:
        slot, id_, directory, empty = job
        started = datetime.datetime.now().astimezone().isoformat()
        if id_ in cfg.COM_REQUIRED_VERIFIER_IDS:
            result = build_system_result(id_, None, "skipped", "Office COM is off on this machine", 0.0, started)
        elif empty or not directory.is_dir():
            result = _build_dim1_format_failure_result(id_)
        else:
            result = run_verifier(
                id_, registry.path_for(id_), directory, started,
                timeout_seconds=args.timeout_seconds, com_enabled=False,
            )
        return slot, id_, result

    with concurrent.futures.ThreadPoolExecutor(args.workers) as pool:
        scored = {(slot, id_): result for slot, id_, result in tqdm(
            pool.map(score, jobs), total=len(jobs), unit="task", disable=None)}

    baseline = {id_: scored.pop(("inputs", id_)) for id_ in ids if ("inputs", id_) in scored}
    lines = []
    for (slot, id_), result in sorted(scored.items()):
        episode = slots[slot].get(id_)
        target = score_dir / "results" / f"r{slot}" / f"{id_}.json"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(result, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
        lines.append({
            "slot": slot,
            "id": id_,
            "episode": episode["key"] if episode else None,
            "episode_status": episode["status"] if episode else "absent",
            "status": result["status"],
            "dim1_pass": result.get("dim1_pass"),
            "total_score": result.get("total_score"),
            "max_score": result.get("max_score"),
            "completion": completion(result),
            "file_name": result.get("file_name"),
            "error": result.get("error"),
        })
    with (score_dir / "results.jsonl").open("w", encoding="utf-8") as handle:
        for line in lines:
            handle.write(json.dumps(line, ensure_ascii=False) + "\n")
    summary = _summarise(run, ids, tasks, slots, lines)
    summary["sanity"] = {
        "dataset": str(dataset) if dataset is not None else None,
        # The completion the untouched inputs earn over the scorable tasks, to read the score against.
        "inputs_completion": round(
            sum(completion(result) or 0.0 for result in baseline.values()) / max(1, summary["overall"]["scorable"]["tasks"]), 4
        ) if baseline else None,
        "inputs_already_score": {
            id_: round(completion(result), 4)
            for id_, result in sorted(baseline.items())
            if completion(result)
        },
    }
    (score_dir / "summary.json").write_text(json.dumps(summary, indent=1, ensure_ascii=False) + "\n")
    print(json.dumps({key: summary[key] for key in ("slots", "overall", "episode_status")}, indent=1, ensure_ascii=False))


def completion(result: dict) -> float | None:
    """The official completion rate as a fraction; None for a skipped verifier."""
    if result["status"] == "skipped":
        return None
    total, maximum = result.get("total_score"), result.get("max_score")
    if result["status"] != "ok" or not result.get("dim1_pass"):
        return 0.0
    if not isinstance(total, (int, float)) or not isinstance(maximum, (int, float)) or maximum <= 0:
        return 0.0
    return max(0.0, total) / maximum


def _task_metadata() -> dict[str, dict]:
    """The checkout's task definitions by three-digit id, for the breakdowns."""
    tasks = {}
    for path in sorted((OFFICEVAL / "data/tasks").glob("officeval_*.json")):
        task = json.loads(path.read_text(encoding="utf-8"))
        tasks[task["id"].removeprefix(cfg.DIR_PREFIX)] = task
    return tasks


def _episodes(run_dir: Path, ids: list[str]) -> dict[str, list[dict]]:
    found: dict[str, list[dict]] = {}
    for id_ in ids:
        task_dir = run_dir / "episodes" / cfg.dir_name(id_)
        for episode_dir in sorted(task_dir.iterdir()) if task_dir.is_dir() else ():
            record_path = episode_dir / "episode.json"
            record = json.loads(record_path.read_text()) if record_path.is_file() else None
            if record is None:
                status = "crashed"  # the task writes its record last; none means it never got there
            elif not record["collected"]:
                status = "no_output"
            else:
                status = "delivered"
            found.setdefault(id_, []).append(
                {"key": episode_dir.name, "dir": episode_dir, "record": record, "status": status}
            )
    return found


def _assign_slots(episodes: dict[str, list[dict]]) -> dict[int, dict[str, dict]]:
    """``rollout-<n>`` to slot n; episodes without an ordinal fill the free slots in key order."""
    slots: dict[int, dict[str, dict]] = collections.defaultdict(dict)
    for id_, group in episodes.items():
        numbered = {int(e["key"].split("-")[1]): e for e in group if e["key"].startswith("rollout-")}
        for slot, episode in numbered.items():
            slots[slot][id_] = episode
        slot = 0
        for episode in (e for e in group if not e["key"].startswith("rollout-")):
            while slot in numbered:
                slot += 1
            slots[slot][id_] = episode
            slot += 1
    return dict(slots) or {0: {}}


def _dataset(episodes: dict[str, list[dict]]) -> Path | None:
    """The snapshot the pool was built from, as the episodes recorded it."""
    for group in episodes.values():
        for episode in group:
            if episode["record"] and (episode["record"].get("record") or {}).get("dataset"):
                return Path(episode["record"]["record"]["dataset"])
    return None


def _stage_inputs(dataset: Path, ids: list[str], target: Path) -> None:
    """Every task's Office inputs as a submission of their own, by the runner's own extensions."""
    sys.path.insert(0, str(OFFICEVAL / "officeval_runner"))
    from src.workspace import OFFICE_EXTENSIONS  # noqa: PLC0415 -- the runner's own list

    for id_ in ids:
        definition = json.loads((dataset / "tasks" / f"{cfg.dir_name(id_)}.json").read_text(encoding="utf-8"))
        for item in definition["origin_files"]:
            if Path(item["dest"]).suffix.lower() in OFFICE_EXTENSIONS:
                destination = target / cfg.dir_name(id_) / item["dest"]
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(dataset / "task_files" / cfg.dir_name(id_) / item["dest"], destination)


def _stage(episode: dict, target: Path) -> None:
    """The episode's deliverables at their paths under ``/workspace``, with the agent's mtimes."""
    record = episode["record"]
    target.mkdir(parents=True, exist_ok=True)
    if record is None:
        return
    for path in record["collected"]:
        relative = Path(path).relative_to(f"/{WORKSPACE}")
        destination = target / relative
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(episode["dir"] / "files" / path.lstrip("/"), destination)
        mtime = (record.get("mtime_ns") or {}).get(path)
        if mtime is not None:
            os.utime(destination, ns=(mtime, mtime))


def _summarise(run: dict, ids: list[str], tasks: dict, slots: dict, lines: list[dict]) -> dict:
    def mean(values: list[float]) -> float:
        return round(sum(values) / len(values), 4) if values else 0.0

    by_key = {(line["slot"], line["id"]): line for line in lines}
    skipped = sorted(id_ for id_ in ids if id_ in cfg.COM_REQUIRED_VERIFIER_IDS)
    scorable = [id_ for id_ in ids if id_ not in skipped]

    def figures(slot_list: list[int], task_ids: list[str]) -> dict:
        """Per task the mean over slots, then the mean over tasks."""
        per_task = {
            id_: [by_key[(slot, id_)]["completion"] or 0.0 for slot in slot_list] for id_ in task_ids
        }
        passed = {id_: [bool(by_key[(slot, id_)]["dim1_pass"]) for slot in slot_list] for id_ in task_ids}
        return {
            "tasks": len(task_ids),
            "completion": mean([mean(values) for values in per_task.values()]),
            "full_completion": mean([mean([float(v == 1.0) for v in values]) for values in per_task.values()]),
            "dim1_pass": mean([mean([float(p) for p in values]) for values in passed.values()]),
        }

    slot_list = sorted(slots)
    groups = {
        field: sorted({tasks[id_][field] for id_ in scorable if id_ in tasks})
        for field in ("operation_intent", "domain")
    }
    return {
        "run_id": run["run_id"],
        "policy": run["submits"][-1]["policy"],
        "scored_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "officeval_commit": subprocess.run(
            ["git", "-C", str(OFFICEVAL), "rev-parse", "HEAD"], capture_output=True, text=True
        ).stdout.strip(),
        "python": sys.executable,
        "optional_tools": {tool: shutil.which(tool) for tool in OPTIONAL_TOOLS},
        "skipped": skipped,
        "slots": {
            f"r{slot}": {"scorable": figures([slot], scorable), "all": figures([slot], ids)} for slot in slot_list
        },
        "overall": {
            "scorable": figures(slot_list, scorable),
            "all": figures(slot_list, ids),
            **{
                f"{field}={value}": figures(slot_list, [id_ for id_ in scorable if tasks[id_][field] == value])
                for field, values in groups.items()
                for value in values
            },
        },
        "episode_status": dict(collections.Counter(line["episode_status"] for line in lines if line["id"] in scorable)),
        "verifier_status": dict(collections.Counter(line["status"] for line in lines)),
        # Scored 0 because the verifier failed or ran out of time, not because the output was judged.
        "errors": {
            f"r{line['slot']}/{line['id']}": line["error"] for line in lines if line["status"] in ("error", "timeout")
        },
    }


if __name__ == "__main__":
    main()
