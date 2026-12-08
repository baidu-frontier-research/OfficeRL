#!/usr/bin/env bash
# Roll a policy out on an external office benchmark and keep what every episode produced.
#
#   examples/external_bench/eval_bench.sh spreadsheetbench Qwen/Qwen3.5-9B
#   examples/external_bench/eval_bench.sh spreadsheetbench \
#       .runtime/ckpts/<run>/global_step_164/huggingface actor_rollout_ref.rollout.val_kwargs.n=4
#
#   # a model somebody else serves
#   BASE_URL=https://openrouter.ai/api/v1 API_KEY=... MODEL=qwen/qwen3.5-9b \
#       examples/external_bench/eval_bench.sh spreadsheetbench
#
# The episodes land in `.runtime/external_bench/<benchmark>/<run>/episodes/`, beside a `run.json`
# that says which policy, pool and code produced them. `<run>` is the policy label and a timestamp,
# `<policy>_<YYYYmmdd_HHMMSS>` -- `Qwen3.5-9B_20261010_102929`, `myrun_step164_20261010_102929`,
# `endpoint_qwen3.5-9b_20261010_102929` -- so a directory listing reads as which policy ran when,
# the same way the trainer's log directories are named. Nothing is scored here: the benchmark's own
# scorer reads that directory afterwards (README.md), and the trainer's reward metrics for this pass
# are 0 by construction.
#
# A checkpoint goes through `eval_checkpoint.sh` with `officerl_9b_external_bench_eval`, so it rolls out exactly
# as the office_rl evaluation does; extra arguments are Hydra overrides for that pass. With
# `BASE_URL` set it goes through `eval_endpoint.sh` instead, and `N`, `LIMIT`, `CONCURRENCY` and
# `MAX_TOTAL_TOKENS` are read from the environment as that script reads them.
#
# Re-running with the same `UNI_AGENT_RUN_ID` continues a killed checkpoint pass: the run directory
# is named from the policy and that stamp, so the same policy and stamp resolve to the same
# directory and episodes already kept are skipped. An endpoint pass has no stable episode key and
# always runs everything.
#
# The agent is the office_rl ReAct one (`task_config_docker.yaml`) unless `TASK_CONFIG` names another
# task base. Another agent records its variant in the run directory name (`<policy>_<variant>_<stamp>`);
# `VARIANT` overrides it explicitly, while the default ReAct agent keeps `<policy>_<stamp>`.

set -euo pipefail

REPO_ROOT="$(git rev-parse --show-toplevel)"
cd "$REPO_ROOT"
export REPO_ROOT

BENCHMARK=${1:?usage: $0 <spreadsheetbench|ppteval|wordeval|officeval> [checkpoint] [hydra overrides...]}
shift

case "$BENCHMARK" in
    spreadsheetbench) DEFAULT_POOL=data/external_bench_spreadsheetbench_verified.parquet ;;
    ppteval) DEFAULT_POOL=data/external_bench_ppteval.parquet ;;
    wordeval) DEFAULT_POOL=data/external_bench_wordeval.parquet ;;
    officeval) DEFAULT_POOL=data/external_bench_officeval.parquet ;;
    *) echo "unknown benchmark: $BENCHMARK" >&2; exit 1 ;;
esac
POOL="$(realpath -m "${POOL:-$DEFAULT_POOL}")"
test -f "$POOL" || { echo "no pool at $POOL; build it with examples/external_bench/bench_pools.ipynb" >&2; exit 1; }

NIGHTLY_PY="${NIGHTLY_PY:-${CONDA_PREFIX:+$CONDA_PREFIX/bin/python}}"
NIGHTLY_PY="${NIGHTLY_PY:-python3}"

TASK_CONFIG="${TASK_CONFIG:-examples/office_rl/task_config_docker.yaml}"
test -f "$TASK_CONFIG" || { echo "no task config at $TASK_CONFIG" >&2; exit 1; }
AGENT="$("$NIGHTLY_PY" - "$TASK_CONFIG" <<'PY'
import sys
import yaml

print(next(e["agent"]["name"] for e in yaml.safe_load(open(sys.argv[1], encoding="utf-8")) if e["name"] == "external_bench"))
PY
)"
if [ -z "${VARIANT+set}" ]; then
    VARIANT="$([ "$AGENT" = react ] || printf '%s' "$AGENT")"
fi

# A readable name for the policy, shared with `eval_checkpoint.sh` so a checkpoint names its run
# directory the same way it names its trainer run.
source "$REPO_ROOT/examples/office_rl/policy_label.sh"

if [ -n "${BASE_URL:-}" ]; then
    : "${MODEL:?set MODEL to the name the endpoint knows the model by}"
    POLICY="endpoint:${MODEL}@${BASE_URL}"
    # The checkpoint path logic does not fit a hosted model, so label it by the name the endpoint
    # knows it as, dropping any `provider/` prefix and marking it as not a local checkpoint.
    LABEL="$(printf '%s' "endpoint_${MODEL##*/}" | tr -c 'A-Za-z0-9._-' '_')"
else
    POLICY=${1:?usage: $0 $BENCHMARK <checkpoint path or hf id> [hydra overrides...]}
    shift
    LABEL="$(derive_policy_label "$POLICY")"
fi

export UNI_AGENT_RUN_ID="${UNI_AGENT_RUN_ID:-$(date +%Y%m%d_%H%M%S)}"
# The directory name a listing reads: which policy ran (LABEL) and when (the stamp). The episodes
# themselves land here too -- `task.py` reads this same variable (plumbed to the Ray workers by
# `submit.sh`) rather than re-deriving the name -- so the two cannot drift. Override it to name a
# run outright.
export UNI_AGENT_RUN_NAME="${UNI_AGENT_RUN_NAME:-${LABEL}${VARIANT:+_$VARIANT}_${UNI_AGENT_RUN_ID}}"
RUN_DIR="$REPO_ROOT/.runtime/external_bench/$BENCHMARK/$UNI_AGENT_RUN_NAME"
mkdir -p "$RUN_DIR"

export TASK_CONFIG

# What produced the episodes, written before any of them exist. A resumed pass appends rather than
# overwrites, so a run finished by two submits says so.
"$NIGHTLY_PY" - "$RUN_DIR/run.json" "$BENCHMARK" "$POLICY" "$POOL" "$TASK_CONFIG" "$@" <<'PY'
import datetime, json, os, subprocess, sys
import yaml

path, benchmark, policy, pool, task_config, *overrides = sys.argv[1:]
git = lambda *args: subprocess.run(["git", *args], capture_output=True, text=True).stdout.strip()
entries = yaml.safe_load(open(task_config, encoding="utf-8"))
entry = next(e for e in entries if e["name"] == "external_bench")
submit = {
    "submitted": datetime.datetime.now().isoformat(timespec="seconds"),
    "policy": policy,
    "pool": pool,
    "overrides": overrides,
    "endpoint_env": {name: os.environ.get(name) for name in ("N", "LIMIT", "MAX_TOTAL_TOKENS")},
    "commit": git("rev-parse", "HEAD"),
    "dirty": bool(git("status", "--porcelain", "--untracked-files=no")),
    "image": entry["sandbox"]["image"],
    "task_config": task_config,
    "agent": entry["agent"],
}
record = json.load(open(path)) if os.path.exists(path) else {
    "benchmark": benchmark,
    "run_id": os.environ["UNI_AGENT_RUN_ID"],
    "run_name": os.environ.get("UNI_AGENT_RUN_NAME", ""),
    "submits": [],
}
record["submits"].append(submit)
open(path, "w").write(json.dumps(record, indent=1) + "\n")
PY

if [ -n "${BASE_URL:-}" ]; then
    # The resolved-rate line it prints is meaningless here: the task returns no reward.
    exec env DATA="$POOL" LOG_DIR="${LOG_DIR:-$RUN_DIR/logs}" ./examples/office_rl/eval_endpoint.sh
fi
# `CONFIG` picks the external-bench eval config; `EXPERIMENT_NAME` names the swanlab run (and the
# trainer's log/ckpt dirs) `eval_<benchmark>_<policy>[_<variant>]` -- the project is already named
# for the model, so the benchmark, the policy and the agent are what tell two runs apart. The
# episodes still land under `.runtime/external_bench/<benchmark>/` by `UNI_AGENT_RUN_NAME`, set
# above and left untouched here.
exec env CONFIG=officerl_9b_external_bench_eval EXPERIMENT_NAME="eval_${BENCHMARK}_${LABEL}${VARIANT:+_$VARIANT}" \
    ./examples/office_rl/eval_checkpoint.sh "$POLICY" \
    "data.val_files=$POOL" \
    "data.train_files=$POOL" \
    "actor_rollout_ref.rollout.custom.agent_framework.agent_runners.task.runner_kwargs.task_config_path=$TASK_CONFIG" \
    "$@"
