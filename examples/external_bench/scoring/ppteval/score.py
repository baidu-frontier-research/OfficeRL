"""Score an external_bench PPT-Eval run with PPT-Eval's own grader.

    ./score.sh <run_dir>            # .runtime/external_bench/ppteval/<run>

The grading is ``ppteval.run_benchmark --verify-only`` from the official checkout, unmodified but
for what ``patient_render.py`` swaps in at run time: its PowerPoint Online export waits for the
editor instead of sleeping a fixed time, so a slow proxy does not leave tasks without screenshots,
and a deck's render is kept by its digest, so bytes rendered once -- the hydrated input an episode
handed back unchanged, a deck graded again in a retry round or a ``--regrade`` -- are not rendered
again. This driver only does what that command cannot:

1. **Lay the run out the way the verifier reads it.** One results directory per rollout slot,
   ``score/r<k>/<task_id>/{result.json, workspace/output/<task_id>.pptx}``: the verifier scores
   exactly one directory per task, so a directory holding two rollouts of a task would silently
   score one of them. A task with no episode in a slot gets no directory, which the verifier
   scores 0 (``no_artifacts_found``) and still counts in its denominator of 120.
2. **Check the baseline.** The grader diffs each output against the registry's input by slide
   hash. An episode whose recorded input digest differs from the checkout's current file started
   from a different deck, and the run is refused rather than scored against the wrong baseline.
3. **Retry what was not graded.** The grader turns any exception during grading -- a judge API
   error, a render that produced no screenshots -- into a score of 0 with a ``Verification error``
   reason, and so ``--retry-infrastructure`` never sees it. Those tasks are re-verified by id; what
   still fails is listed, with its error, next to the score.
4. **Aggregate across rollouts,** which PPT-Eval has no notion of.

Rendering is ``--conversion-mode libreoffice+poppler`` by default: local LibreOffice to PDF to
pdftoppm, seconds a deck and no OneDrive. ``online`` renders through PowerPoint Online, the same
renderer the hydrated originals' slide images came from, and keeps renders in ``.render_cache/``
next to the runs, the hydrated inputs' among them. Slots are graded one after another, and within one each
task with an output is its own ``--concurrent 1 --task-ids <id>`` process, ``--concurrent K`` of
them at a time, taken from a queue: a render can take from one minute to fifteen, and the
verifier's own ``--concurrent K`` deals the tasks into K fixed shards up front, so the slot lasted
as long as its unluckiest shard. The tasks without an output share one process. Each process
appends to the slot's ``results_worker_0.jsonl``; the slot's ``benchmark_summary.json`` is combined
from those lines once all have run. A ``--concurrent 1`` verifier looks in every ``shard_<i>/`` too,
so a slot laid out sharded by an earlier version is graded where it lies.
"""

from __future__ import annotations

import argparse
import collections
import datetime
import hashlib
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

from tqdm import tqdm


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("run_dir", type=Path)
    parser.add_argument("--retries", type=int, default=2, help="re-verification rounds for ungraded tasks")
    parser.add_argument("--slots", type=int, nargs="*", help="grade only these rollout slots")
    parser.add_argument("--regrade", action="store_true", help="discard an earlier score/ and grade from scratch")
    parser.add_argument("--concurrent", type=int, default=8, help="tasks graded at once within a slot")
    parser.add_argument(
        "--conversion-mode",
        default="libreoffice+poppler",
        help="the grader's renderer; `online` (PowerPoint Online) matches how the hydrated "
        "originals were rendered, the local libreoffice modes are far faster",
    )
    args = parser.parse_args()

    ppteval_root = Path(os.environ["PPTEVAL_ROOT"])
    python = sys.executable
    run_dir = args.run_dir.resolve()
    run = json.loads((run_dir / "run.json").read_text())
    registry = json.loads((ppteval_root / "task_registry/tasks.json").read_text())
    score_dir = run_dir / "score"
    if args.regrade and score_dir.exists():
        shutil.rmtree(score_dir)

    episodes = _episodes(run_dir, registry)
    _check_baseline(episodes, ppteval_root)
    slots = _assign_slots(episodes)
    wanted = sorted(slots) if args.slots is None else args.slots
    if args.conversion_mode == "online":
        render_cache = run_dir.parent / ".render_cache"
        _cache_inputs(registry, ppteval_root, render_cache)
        os.environ["PPTEVAL_RENDER_CACHE"] = str(render_cache)

    for slot in wanted:
        results_dir = score_dir / f"r{slot}"
        if not results_dir.exists():
            _lay_out(results_dir, slots[slot])
        log = score_dir / f"r{slot}.log"
        started = time.time()
        for attempt in range(1 + args.retries):
            pending = _pending(results_dir, registry)
            if not pending:
                break
            if attempt:
                print(f"r{slot}: re-verifying {len(pending)} ungraded task(s), round {attempt}")
            _verify(python, ppteval_root, results_dir, log, pending, args.conversion_mode, args.concurrent)
        # Every process rewrote the summary from the lines there were when it ended; this one has all.
        _combine(python, ppteval_root, results_dir, started)

    summary = _summarise(run, registry, score_dir, wanted, ppteval_root, args.conversion_mode)
    (score_dir / "summary.json").write_text(json.dumps(summary, indent=1, ensure_ascii=False) + "\n")
    print(json.dumps({key: summary[key] for key in ("slots", "overall", "ungraded")}, indent=1, ensure_ascii=False))


def _episodes(run_dir: Path, registry: dict) -> dict[str, list[dict]]:
    """Task id -> its episodes, each with the output it delivered (or None) and its record."""
    found: dict[str, list[dict]] = {}
    for task_id in registry:
        task_dir = run_dir / "episodes" / task_id.replace("/", "_")
        for episode_dir in sorted(task_dir.iterdir()) if task_dir.is_dir() else ():
            record_path = episode_dir / "episode.json"
            record = json.loads(record_path.read_text()) if record_path.is_file() else None
            outputs = sorted((episode_dir / "files/workspace/output").glob("*.pptx"))
            found.setdefault(task_id, []).append(
                {"key": episode_dir.name, "record": record, "output": outputs[0] if record and outputs else None}
            )
    return found


def _check_baseline(episodes: dict[str, list[dict]], ppteval_root: Path) -> None:
    digests: dict[str, str] = {}
    mismatched = []
    for task_id, group in episodes.items():
        for episode in group:
            recorded = (episode["record"] or {}).get("record") or {}
            if not recorded:
                continue
            path = ppteval_root / recorded["input_file"]
            if path not in digests:
                digests[path] = hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else "missing"
            if digests[path] != recorded["input_sha256"]:
                mismatched.append(f"{task_id}/{episode['key']}: {recorded['input_file']}")
    if mismatched:
        raise SystemExit(
            "these episodes started from a different input than the checkout now holds (re-hydrated "
            "since the pool was built?), so the grader would diff them against the wrong baseline:\n  "
            + "\n  ".join(mismatched[:20])
        )


def _assign_slots(episodes: dict[str, list[dict]]) -> dict[int, dict[str, dict]]:
    """Slot k -> task id -> the episode graded in it.

    ``rollout-<n>`` goes to slot n, so slot k is the same rollout ordinal for every task. Episodes
    without an ordinal (an endpoint pass) fill the slots in the order their keys sort.
    """
    slots: dict[int, dict[str, dict]] = collections.defaultdict(dict)
    for task_id, group in episodes.items():
        numbered = {int(e["key"].split("-")[1]): e for e in group if e["key"].startswith("rollout-")}
        free = iter(e for e in group if not e["key"].startswith("rollout-"))
        for slot, episode in numbered.items():
            slots[slot][task_id] = episode
        slot = 0
        for episode in free:
            while slot in numbered:
                slot += 1
            slots[slot][task_id] = episode
            slot += 1
    return dict(slots)


def _cache_inputs(registry: dict, ppteval_root: Path, render_cache: Path) -> None:
    """Enter each hydrated input's slide images in the render cache under the input's digest.

    They are what PowerPoint Online rendered that deck as during hydration, and an episode that
    hands the input back unchanged is then graded on them instead of rendering it once more.
    """
    render_cache.mkdir(parents=True, exist_ok=True)
    for deck in sorted({task["file_path"] for task in registry.values()}):
        pptx = ppteval_root / deck
        images = pptx.with_suffix(".zip")
        if not (pptx.is_file() and images.is_file()):
            continue
        kept = render_cache / f"{hashlib.sha256(pptx.read_bytes()).hexdigest()}.zip"
        if not kept.is_file():
            partial = kept.with_name(f"{kept.name}.{os.getpid()}.partial")
            shutil.copyfile(images, partial)
            os.replace(partial, kept)


def _lay_out(results_dir: Path, tasks: dict[str, dict]) -> None:
    """Put each task where a ``--concurrent 1`` verifier looks for it: ``<results_dir>/<task_id>``."""
    for task_id, episode in tasks.items():
        task_dir = results_dir / task_id
        record = episode["record"] or {}
        status = "crashed" if episode["record"] is None else ("success" if episode["output"] else "no_output")
        # No task_id key: a result file carrying one is read by the summary as a score of its own.
        result = {
            "execution_status": status,
            "agent_steps": record.get("steps") or 0,
            "execution_time_seconds": record.get("elapsed_s") or 0,
            "episode": episode["key"],
        }
        task_dir.mkdir(parents=True)
        (task_dir / "result.json").write_text(json.dumps(result, indent=1) + "\n")
        if episode["output"] is not None:
            target = task_dir / "workspace/output" / f"{task_id}{episode['output'].suffix}"
            target.parent.mkdir(parents=True)
            shutil.copyfile(episode["output"], target)


def _pending(results_dir: Path, registry: dict) -> list[str]:
    """Tasks still to grade: those the verifier has written no result for, and those it did not grade."""
    results = _official_results(results_dir)
    ungraded = _ungraded(results_dir)
    return [task_id for task_id in registry if task_id not in results or task_id in ungraded]


def _verify(
    python: str,
    ppteval_root: Path,
    results_dir: Path,
    log: Path,
    task_ids: list[str],
    mode: str,
    concurrent: int,
) -> None:
    """Grade ``task_ids``, each one with an output its own verifier process, ``concurrent`` at a time.

    The tasks without an output -- scored 0 without rendering or judging -- go to one process of
    their own. Every process is ``--concurrent 1``, which looks for the task in every shard and
    appends its result to the slot's own ``results_worker_0.jsonl``.
    """
    base = [
        python,
        str(Path(__file__).with_name("patient_render.py")),
        "--verify-only",
        "--results-dir",
        str(results_dir),
        "--conversion-mode",
        mode,
        "--concurrent",
        "1",
        "--task-ids",
    ]
    outputs = {d.name: d for root in _roots(results_dir) for d in root.iterdir() if (d / "workspace/output").is_dir()}
    graded_here = [task_id for task_id in task_ids if task_id in outputs]
    empty = [task_id for task_id in task_ids if task_id not in outputs]
    queue = collections.deque(base + [task_id] for task_id in graded_here)
    if empty:
        queue.appendleft(base + [",".join(empty)])
    task_dirs = [outputs[task_id] for task_id in graded_here]
    started = time.time()
    print(f"{results_dir.name}: grading {len(task_dirs)} task(s), {concurrent} at a time; log: {log}", flush=True)
    # Unbuffered, so the log is current while grading and lines of parallel processes stay whole.
    env = {**os.environ, "PYTHONUNBUFFERED": "1"}
    running: list[subprocess.Popen] = []
    with log.open("a") as handle, tqdm(
        total=len(task_dirs), desc=results_dir.name, unit="task", disable=None
    ) as bar:
        while queue or running:
            for _ in range(30):
                running = [process for process in running if process.poll() is None]
                while queue and len(running) < concurrent:
                    command = queue.popleft()
                    stamp = datetime.datetime.now().isoformat(timespec="seconds")
                    handle.write(f"\n=== {stamp} {' '.join(command[1:])}\n")
                    handle.flush()
                    # The grader's own output goes to the log; the terminal gets a count of graded tasks.
                    running.append(
                        subprocess.Popen(command, cwd=ppteval_root, stdout=handle, stderr=subprocess.STDOUT, env=env)
                    )
                if not (queue or running):
                    break
                time.sleep(1)
                bar.refresh()
            graded = sum(
                any(f.stat().st_mtime >= started for f in d.glob("verification_*.json")) for d in task_dirs
            )
            if bar.disable:
                elapsed = datetime.timedelta(seconds=int(time.time() - started))
                print(f"{results_dir.name}: {graded}/{len(task_dirs)} graded, {elapsed} elapsed", flush=True)
            else:
                bar.update(graded - bar.n)


def _combine(python: str, ppteval_root: Path, results_dir: Path, started: float) -> None:
    """Write the slot's ``benchmark_summary.json`` from all its result lines, with the verifier's own code."""
    code = (
        "import sys; from pathlib import Path; from ppteval.run_benchmark import combine_worker_results; "
        "combine_worker_results(Path(sys.argv[1]), float(sys.argv[2]))"
    )
    subprocess.run([python, "-c", code, str(results_dir), str(started)], cwd=ppteval_root, check=True)


def _roots(results_dir: Path) -> list[Path]:
    """The slot's results directory and its shards, where the verifier keeps task dirs and results."""
    return [results_dir, *sorted(p for p in results_dir.glob("shard_*") if p.is_dir())]


def _latest_verification(task_dir: Path) -> dict | None:
    files = sorted(task_dir.glob("verification_*.json"), key=lambda p: int(p.stem.split("_")[1]))
    return json.loads(files[-1].read_text()) if files else None


def _ungraded(results_dir: Path) -> dict[str, str]:
    """Tasks that have an output but no grade: the grader raised instead of judging."""
    found = {}
    for task_dir in (d for root in _roots(results_dir) for d in root.iterdir()):
        if not (task_dir / "workspace/output").is_dir():
            continue
        verification = _latest_verification(task_dir)
        details = (verification or {}).get("evaluation_details") or {}
        reason = details.get("reason") or ""
        if verification is None or reason.startswith("Verification error"):
            error = (details.get("details") or {}).get("type") or "no verification written"
            found[task_dir.name] = f"{error}: {reason[:200]}"
    return found


def _official_results(results_dir: Path) -> dict[str, dict]:
    """Task id -> the verifier's own result line, last one written winning, as its summary reads them."""
    results: dict[str, dict] = {}
    worker_files = (f for root in _roots(results_dir) for f in root.glob("results_worker_*.jsonl"))
    for worker_file in sorted(worker_files, key=lambda p: p.stat().st_mtime):
        for line in worker_file.read_text().splitlines():
            if line.strip():
                result = json.loads(line)
                results[result["task_id"]] = result
    return results


def _summarise(run: dict, registry: dict, score_dir: Path, slots: list[int], ppteval_root: Path, mode: str) -> dict:
    per_slot, scores, ungraded = {}, collections.defaultdict(list), {}
    for slot in slots:
        results_dir = score_dir / f"r{slot}"
        official = json.loads((results_dir / "benchmark_summary.json").read_text())["overall_stats"]
        per_slot[f"r{slot}"] = {
            key: official.get(key) for key in ("total_tasks", "avg_score", "success_rate", "pass_rate_strict")
        }
        results = _official_results(results_dir)
        for task_id in registry:
            scores[task_id].append(float((results.get(task_id) or {}).get("score") or 0.0))
        ungraded.update({f"r{slot}/{task_id}": error for task_id, error in _ungraded(results_dir).items()})

    def aggregate(task_ids: list[str]) -> dict:
        means = [sum(scores[t]) / len(scores[t]) for t in task_ids]
        return {
            "tasks": len(task_ids),
            "avg_score": round(sum(means) / len(means), 4),
            "success_rate": round(
                sum(sum(s == 1.0 for s in scores[t]) / len(scores[t]) for t in task_ids) / len(task_ids), 4
            ),
            "any_success": round(sum(any(s == 1.0 for s in scores[t]) for t in task_ids) / len(task_ids), 4),
        }

    by_difficulty = collections.defaultdict(list)
    for task_id, task in registry.items():
        by_difficulty[(task.get("misc") or {}).get("difficulty") or "unknown"].append(task_id)
    return {
        "run_id": run["run_id"],
        "policy": run["submits"][-1]["policy"],
        "scored_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "ppteval_commit": subprocess.run(
            ["git", "-C", str(ppteval_root), "rev-parse", "HEAD"], capture_output=True, text=True
        ).stdout.strip(),
        "judge": os.environ.get("RUBRIC_DEFAULT_LLM"),
        "conversion_mode": mode,
        "slots": per_slot,
        "overall": {
            "all": aggregate(list(registry)),
            **{name: aggregate(ids) for name, ids in sorted(by_difficulty.items())},
        },
        # Scored 0 because grading itself failed after every retry, not because the output was judged.
        "ungraded": ungraded,
    }


if __name__ == "__main__":
    main()
