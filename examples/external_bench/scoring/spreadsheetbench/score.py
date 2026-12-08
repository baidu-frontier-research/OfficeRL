"""Score an external_bench SpreadsheetBench run with the benchmark's own comparison code.

    python score.py <run_dir>            # .runtime/external_bench/spreadsheetbench/<run>

Reads, never writes, the run's episodes; everything it produces goes to ``<run_dir>/score/``.

What is official and used unmodified, from the SpreadsheetBench checkout:
  * ``evaluation/open_spreadsheet.py`` recalculates each workbook through LibreOffice. It
    overwrites in place, so it runs on copies; the episodes keep the files as the agent left them.
  * ``evaluation/evaluation.py:compare_workbooks`` compares the answer range, and any exception
    counts as a fail, as in the official loop.

What this driver adds, because ``evaluation.py``'s own loop cannot read this run (it hard-codes
three ``_answer.xlsx`` cases per task and compares the *input* file, the output line being
commented out): finding the Verified golden files, grouping several rollouts per task, and
aggregating -- the repository ships no aggregation at all.

Denominator is ``dataset.json``: a task whose episode crashed or never wrote its output scores 0
and stays in. Recalculation runs inside the rollout image, with ``--network none``, so the formulas
are evaluated by the LibreOffice the agent itself checked its work with.

Two figures per run, both reported, neither silently preferred:
  * ``golden=raw`` -- the golden files as shipped. Some Verified goldens hold formulas with no
    cached value, which read back as empty, so those tasks can only be passed by an output that
    also leaves them empty.
  * ``golden=recalculated`` -- the goldens recalculated the same way as the outputs.
and each over ``all`` tasks and over ``official`` (the ``exclude``-flagged ones left out).
"""

import argparse
import collections
import contextlib
import datetime
import io
import json
import shutil
import subprocess
import sys
from pathlib import Path

from tqdm import tqdm

SSB = Path(__file__).resolve().parents[4] / "third_party/SpreadsheetBench"  # the submodule; --ssb-repo points elsewhere
DATASET = SSB / "data/spreadsheetbench_verified_400"


def compare(golden, proc, item):
    try:
        return bool(compare_workbooks(str(golden), str(proc), item["instruction_type"], item["answer_position"])[0])
    except Exception:  # noqa: BLE001 -- the official loop scores any exception as a fail
        return False


def stats(passes, tasks):
    """Per task, the mean over its episodes (and whether any passed); then the mean over tasks.

    Verified has one test case per task, so the official soft and hard restriction coincide and
    this per-episode pass is both.
    """
    per_task = [passes.get(str(item["id"]), []) for item in tasks]
    n = len(tasks)
    return {
        "tasks": n,
        "mean": round(sum(sum(p) / len(p) if p else 0.0 for p in per_task) / n, 4) if n else None,
        "any_pass": round(sum(any(p) for p in per_task) / n, 4) if n else None,
        "tasks_without_episodes": sum(not p for p in per_task),
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("run_dir", type=Path)
    parser.add_argument("--ssb-repo", type=Path, default=SSB)
    parser.add_argument("--dataset", type=Path, default=DATASET, help="extracted Verified-400 root")
    parser.add_argument("--image", default=None, help="default: the image the run's last submit recorded")
    parser.add_argument("--shards", type=int, default=8, help="recalculation containers run in parallel")
    args = parser.parse_args()
    run_dir = args.run_dir.resolve()
    run = json.loads((run_dir / "run.json").read_text())
    image = args.image or run["submits"][-1]["image"]
    items = json.loads((args.dataset / "dataset.json").read_text())
    score_dir, stage = run_dir / "score", run_dir / "score/recalc"
    if score_dir.exists():
        shutil.rmtree(score_dir)

    # 1. Each task's golden and initial file; each episode of the run with the output it delivered, or why none.
    by_id, raw_golden, initial, episodes = {}, {}, {}, []
    for item in items:
        i, task_dir = str(item["id"]), args.dataset / item["spreadsheet_path"]
        by_id[i] = item
        # The Verified golden: numbered, or unnumbered in five tasks, or misnumbered in one.
        found = [p for p in (task_dir / f"1_{i}_golden.xlsx", task_dir / "golden.xlsx") if p.is_file()]
        raw_golden[i] = found[0] if found else sorted(task_dir.glob("*_golden.xlsx"))[0]
        init = task_dir / f"1_{i}_init.xlsx"
        initial[i] = init if init.is_file() else task_dir / "initial.xlsx"
        for episode_dir in sorted((run_dir / "episodes" / i.replace("/", "_")).glob("*")):
            output = episode_dir / "files/workspace/output" / f"1_{i}_output.xlsx"
            status = "delivered" if output.is_file() else "no_output"
            if not (episode_dir / "episode.json").is_file():
                status = "crashed"  # the task writes its record last; none means it never got there
            episodes.append({"id": i, "key": episode_dir.name, "status": status, "output": output})

    # 2. Recalculate copies (open_spreadsheet.py overwrites in place), round-robin over --shards directories with
    # one container each, since concurrent soffice processes sharing a profile interfere.
    outputs, goldens = {}, {}
    for n, e in enumerate(e for e in episodes if e["status"] == "delivered"):
        copy = stage / f"outputs/shard_{n % args.shards}" / f"{e['id'].replace('/', '_')}__{e['key']}.xlsx"
        copy.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(e["output"], copy)
        outputs[e["id"], e["key"]] = copy
    for n, i in enumerate(by_id):
        copy = stage / f"golden/shard_{n % args.shards}" / f"{i.replace('/', '_')}.xlsx"
        copy.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(raw_golden[i], copy)
        goldens[i] = copy

    docker = ["docker", "run", "--rm", "--network", "none"]
    recalc = ["-v", f"{args.ssb_repo / 'evaluation'}:/ssb:ro", image, "python", "/ssb/open_spreadsheet.py"]
    failed = []
    for kind in ("outputs", "golden"):  # one after the other
        procs = []
        for d in sorted((stage / kind).glob("shard_*")):
            cmd = [*docker, "-v", f"{d}:/d", *recalc, "--dir_path", "/d", "--backend", "libreoffice"]
            procs.append(subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True))
        log = [
            line
            for p in tqdm(procs, desc=f"recalculate {kind}", unit="shard", disable=None)
            for line in p.communicate()[0].splitlines()
        ]
        failed += [x for x in log if x.startswith(("LibreOffice error", "Timeout", "Converted file not found"))]

    # 3. Compare with the official compare_workbooks, imported here since --ssb-repo gives its path. Its
    # cell_level_compare prints a line per range; stdout is muted and only the verdict kept.
    sys.path.insert(0, str(args.ssb_repo / "evaluation"))
    from evaluation import compare_workbooks  # the official module, unmodified

    results = []
    with contextlib.redirect_stdout(io.StringIO()):
        for e in tqdm(episodes, desc="compare", unit="wb", disable=None):
            item, proc = by_id[e["id"]], outputs.get((e["id"], e["key"]))
            r = {"id": e["id"], "key": e["key"], "status": e["status"], "instruction_type": item["instruction_type"]}
            r["pass_golden_raw"] = proc is not None and compare(raw_golden[e["id"]], proc, item)
            r["pass_golden_recalculated"] = proc is not None and compare(goldens[e["id"]], proc, item)
            results.append(r)
        # What no output could change: a golden that fails against itself cannot be matched, and an initial file
        # that already passes needs no work. Reported beside the score, not removed from it.
        sanity = {
            "golden_fails_itself": sorted(
                i
                for i, item in tqdm(by_id.items(), desc="sanity(golden)", unit="wb", disable=None)
                if not compare(goldens[i], goldens[i], item)
            ),
            "initial_already_passes": sorted(
                i
                for i, item in tqdm(by_id.items(), desc="sanity(initial)", unit="wb", disable=None)
                if compare(goldens[i], initial[i], item)
            ),
        }

    # 4. Aggregate per golden variant and task subset, overall and per instruction type; write.
    scores = {}
    for variant in ("raw", "recalculated"):
        passes = collections.defaultdict(list)
        for r in results:
            passes[r["id"]].append(r[f"pass_golden_{variant}"])
        for subset in ("all", "official"):
            tasks = [item for item in items if subset == "all" or not item.get("exclude")]
            report = scores[f"golden={variant}/{subset}"] = stats(passes, tasks)
            for t in sorted({item["instruction_type"] for item in tasks}):
                report[t] = stats(passes, [item for item in tasks if item["instruction_type"] == t])

    git = subprocess.run(["git", "-C", args.ssb_repo, "rev-parse", "HEAD"], capture_output=True, text=True)
    soffice = subprocess.run([*docker, image, "soffice", "--version"], capture_output=True, text=True)
    summary = {
        "run_id": run["run_id"],
        "policy": run["submits"][-1]["policy"],
        "scored_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "ssb_commit": git.stdout.strip(),
        "dataset": str(args.dataset),
        "image": image,
        "libreoffice": soffice.stdout.strip(),
        "episodes": len(episodes),
        "episode_status": dict(collections.Counter(r["status"] for r in results)),
        "recalculation_failures": failed,
        "sanity": sanity,
        "scores": scores,
    }
    (score_dir / "results.jsonl").write_text("".join(json.dumps(r, ensure_ascii=False) + "\n" for r in results))
    (score_dir / "summary.json").write_text(json.dumps(summary, indent=1, ensure_ascii=False) + "\n")
    print(json.dumps({"scores": summary["scores"], "episode_status": summary["episode_status"]}, indent=1))
