"""Score an external_bench WordEval run with WordEval's own evaluator.

    ./score.sh export <run_dir>       # Linux: the run's episodes -> score/predictions/r<slot>/
    .\\evaluate.ps1 ...                 # Windows with desktop Word: the official evaluator, per slot
    ./score.sh summarize <run_dir>    # Linux: score/results/r<slot>.json -> score/summary.json

WordEval's evaluator (``scripts/evaluate_wordeval.py``, method ``word_object``) reads every
prediction through Word's object model over COM, so it runs only on Windows with Microsoft Word
installed; there is no saved-file path to fall back on. This driver does the two halves that need
no Word, and leaves the evaluation itself to the official script, unmodified, on that machine:

``export`` writes, for each rollout slot, the prediction layout the evaluator reads,
``score/predictions/r<slot>/{track}/{case_id}/pred.docx``: the ``pred.docx`` each episode handed
back. A case without one in a slot -- a crashed episode, or one that saved nothing -- gets no file,
which the evaluator counts as ``missing`` and scores 0 in its own denominator (546 + 96 = 642).
Each episode's input digest is checked against the checkout's input first. ``score/episodes.jsonl``
lists every episode with its status and the digest of the prediction exported for it.

``summarize`` reads the official reports, one per slot, and checks each against this checkout and
this export before using it: the release manifest was verified (``--release-manifest``), the
oracles are this checkout's, and every prediction the report saw has the digest exported here.
``score/summary.json`` carries the official ``pass_rate`` per slot (overall, per track, and the
group macro over ``source_command``), the infrastructure gate, the Word build the report records,
their means over slots, and a per-behavior breakdown read from ``oracle.jsonl``.
"""

import argparse
import collections
import datetime
import hashlib
import json
import shutil
import subprocess
import sys
from pathlib import Path

WORDEVAL = Path(__file__).resolve().parents[4] / "third_party/WordEval"
TRACKS = ("atomic", "compositional")
METHOD = "word_object"  # the primary score; word_revision is the paper appendix's comparison

parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
parser.add_argument("step", choices=["export", "summarize"])
parser.add_argument("run_dir", type=Path)
args = parser.parse_args()
run_dir = args.run_dir.resolve()
run = json.loads((run_dir / "run.json").read_text())
score_dir = run_dir / "score"


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# The case list and, for the breakdown only, each case's behavior: the oracle is the scorer's to read.
cases = {}
for track in TRACKS:
    for line in (WORDEVAL / "wordeval" / track / "oracle.jsonl").read_text(encoding="utf-8").splitlines():
        if line.strip():
            row = json.loads(line)
            cases[row["case_id"]] = {"track": track, "behavior": row["behavior"], "input_document": row["input_document"]}

if args.step == "export":
    # 1. Every episode of the run, in a rollout slot: `rollout-<n>` is slot n; an episode without an
    #    ordinal (a bare endpoint's `ep-<uuid>`) fills the free slots in key order.
    episodes, mismatched = [], []
    for case_id, case in cases.items():
        group = sorted(p for p in (run_dir / "episodes" / case_id).glob("*") if p.is_dir())
        numbered = {int(p.name.split("-")[1]): p for p in group if p.name.startswith("rollout-")}
        slots, slot = dict(numbered), 0
        for p in (p for p in group if not p.name.startswith("rollout-")):
            while slot in slots:
                slot += 1
            slots[slot] = p
        input_sha = sha256(WORDEVAL / "wordeval" / case["track"] / case["input_document"])
        for slot, episode_dir in sorted(slots.items()):
            e = {"slot": slot, "id": case_id, "track": case["track"], "key": episode_dir.name, "pred_sha256": None}
            pred = episode_dir / "files/workspace/pred.docx"
            if not (episode_dir / "episode.json").is_file():
                e["status"] = "crashed"  # the task writes its record last; none means it never got there
            elif not pred.is_file():
                e["status"] = "missing_output"
            else:
                record = json.loads((episode_dir / "episode.json").read_text(encoding="utf-8"))["record"]
                if record["input_sha256"] != input_sha:
                    mismatched.append(f"{case_id}/{episode_dir.name}")
                e["pred_sha256"] = sha256(pred)
                e["status"] = "no_change" if e["pred_sha256"] == input_sha else "ok"
                e["pred"] = pred
            episodes.append(e)
    if mismatched:
        sys.exit(f"{len(mismatched)} episodes started from an input other than the checkout's, e.g. {mismatched[:3]}: "
                 "rebuild the pool and roll out again.")
    if not episodes:
        sys.exit(f"no episodes of a WordEval case under {run_dir / 'episodes'}")

    # 2. The evaluator's layout, one tree per slot. A case with no prediction in a slot gets no file.
    shutil.rmtree(score_dir, ignore_errors=True)
    for e in episodes:
        if e.get("pred"):
            target = score_dir / "predictions" / f"r{e['slot']}" / e["track"] / e["id"] / "pred.docx"
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(e.pop("pred"), target)
    for slot in sorted({e["slot"] for e in episodes}):
        (score_dir / "predictions" / f"r{slot}").mkdir(parents=True, exist_ok=True)  # even a slot of crashes
    (score_dir / "episodes.jsonl").write_text("".join(json.dumps(e) + "\n" for e in episodes), encoding="utf-8")
    commit = subprocess.run(["git", "-C", WORDEVAL, "rev-parse", "HEAD"], capture_output=True, text=True).stdout.strip()
    print(json.dumps({"episodes": len(episodes), "status": dict(collections.Counter(e["status"] for e in episodes)),
                      "slots": sorted({e["slot"] for e in episodes})}, indent=1))
    print(f"\nNext, on Windows with desktop Word and a WordEval checkout at {commit}:\n"
          f"  copy {score_dir / 'predictions'} there, run evaluate.ps1 on it, and copy its results\\ back to\n"
          f"  {score_dir / 'results'}/; then ./score.sh summarize {run_dir}")

else:
    # 3. The official reports, one per slot, each checked against this checkout and this export.
    episodes = [json.loads(line) for line in (score_dir / "episodes.jsonl").read_text(encoding="utf-8").splitlines()]
    exported = {(e["slot"], e["id"]): e["pred_sha256"] for e in episodes}
    slots = sorted({e["slot"] for e in episodes})
    oracle_sha = {track: sha256(WORDEVAL / "wordeval" / track / "oracle.jsonl") for track in TRACKS}
    reports, problems = {}, []
    for slot in slots:
        path = score_dir / "results" / f"r{slot}.json"
        if not path.is_file():
            problems.append(f"r{slot}: no {path.name} under {path.parent}")
            continue
        report = json.loads(path.read_text(encoding="utf-8"))
        provenance = report["provenance"]
        if not provenance["release_integrity"].get("verified"):
            problems.append(f"r{slot}: the release manifest was not verified (run evaluate_wordeval.py with --release-manifest)")
        if set(report["tracks"]) != set(TRACKS):
            problems.append(f"r{slot}: tracks {sorted(report['tracks'])}, not both")
        for track in TRACKS:
            if provenance["oracles"].get(track, {}).get("sha256") != oracle_sha[track]:
                problems.append(f"r{slot}: the {track} oracle is not this checkout's")
        if METHOD not in report["methods"]:
            problems.append(f"r{slot}: no {METHOD} results")
        for track, track_report in report["tracks"].items():
            for case_id, result in track_report["results"].items():
                seen = result["artifacts"]["prediction"]
                if seen.get("sha256") != exported.get((slot, case_id)):
                    problems.append(f"r{slot}: {track}/{case_id} was evaluated on a prediction other than the one exported")
        reports[slot] = report
    if problems:
        sys.exit(f"{len(problems)} problems with score/results/:\n  " + "\n  ".join(problems[:20]))

    # 4. One line per slot and case: the evaluator's verdict, next to the episode it came from.
    by_case = {(e["slot"], e["id"]): e for e in episodes}
    lines = []
    for slot, report in reports.items():
        for track in TRACKS:
            for case_id, result in report["tracks"][track]["results"].items():
                verdict = result["methods"].get(METHOD, {})
                e = by_case.get((slot, case_id), {"key": None, "status": "no_episode"})
                lines.append({"slot": slot, "id": case_id, "track": track, "behavior": cases[case_id]["behavior"],
                              "source_command": result.get("source_command"), "key": e["key"], "episode_status": e["status"],
                              "status": verdict.get("status", "error"), **{k: v for k, v in verdict.items() if k != "status"}})
    (score_dir / "results.jsonl").write_text("".join(json.dumps(line, ensure_ascii=False) + "\n" for line in lines), encoding="utf-8")

    # 5. The official numbers per slot, their mean over slots, and a breakdown by behavior.
    def mean(values):
        return round(sum(values) / len(values), 2) if values else 0.0

    per_slot = {}
    for slot, report in reports.items():
        overall = report["methods"][METHOD]
        per_slot[f"r{slot}"] = {
            "pass_rate": overall["pass_rate"],
            **{k: overall[k] for k in ("expected", "passed", "failed", "error", "missing")},
            **{track: report["tracks"][track]["methods"][METHOD]["pass_rate"] for track in TRACKS},
            "group_macro_pass_rate": report["groups"]["methods"][METHOD]["macro_pass_rate"],
            "infra_gate_exceeded": report["infrastructure"]["gate_exceeded"],
            "word": report["provenance"]["environment"]["office"].get("WINWORD.EXE", {}).get("file_version"),
        }
    behaviors = sorted({c["behavior"] for c in cases.values()})
    by_behavior = {}
    for track in TRACKS:
        for behavior in behaviors:
            ids = {i for i, c in cases.items() if c["track"] == track and c["behavior"] == behavior}
            if ids:
                rates = [100 * sum(l["status"] == "passed" for l in lines if l["slot"] == slot and l["id"] in ids) / len(ids) for slot in reports]
                by_behavior[f"{track}/{behavior}"] = {"cases": len(ids), "pass_rate": mean(rates)}
    summary = {
        "run_id": run["run_id"],
        "policy": run["submits"][-1]["policy"],
        "scored_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "wordeval_commit": subprocess.run(["git", "-C", WORDEVAL, "rev-parse", "HEAD"], capture_output=True, text=True).stdout.strip(),
        "method": METHOD,
        "episodes": len(episodes),
        "episode_status": dict(collections.Counter(e["status"] for e in episodes)),
        "slots": per_slot,
        "mean_over_slots": {k: mean([s[k] for s in per_slot.values()]) for k in ("pass_rate", *TRACKS, "group_macro_pass_rate")},
        "by_behavior": by_behavior,
        "word_versions": sorted({str(s["word"]) for s in per_slot.values()}),
    }
    (score_dir / "summary.json").write_text(json.dumps(summary, indent=1, ensure_ascii=False) + "\n")
    print(json.dumps({k: summary[k] for k in ("episode_status", "slots", "mean_over_slots")}, indent=1))
    if any(s["infra_gate_exceeded"] for s in per_slot.values()):
        print("the evaluator's infrastructure gate was exceeded (Word errors > 1% of evaluated cases): rerun those slots")
