#!/usr/bin/env bash
# Score a model somebody else serves -- OpenRouter, a gateway, another job's engine -- on an
# office_rl pool.
#
#   BASE_URL=https://openrouter.ai/api/v1 API_KEY=sk-or-... MODEL=qwen/qwen3.5-9b \
#       examples/office_rl/eval_endpoint.sh
#
# For a checkpoint on this cluster's own GPUs, use `eval_checkpoint.sh` instead. That path lets
# verl place the engines across both nodes, reports the pool's mean reward rather than an
# all-rules-passed rate, and re-decides nothing that the RL configs have already settled. This
# script covers the one case it structurally cannot: a policy this job does not hold the weights
# for, reached over an OpenAI-compatible endpoint.
#
# The episodes still run in the local Docker sandbox and are scored by the same frozen
# `officerl_rules` rules, so a number from here and a number from `eval_checkpoint.sh` are measuring
# the same thing -- but read them as two summaries, not one: this prints `resolved`, the
# all-rules-passed rate, and `eval_checkpoint.sh` reports a mean score.

set -euo pipefail

REPO_ROOT="$(git rev-parse --show-toplevel)"
cd "$REPO_ROOT"

: "${BASE_URL:?set BASE_URL to the OpenAI-compatible endpoint}"
: "${MODEL:?set MODEL to the name that endpoint knows the model by}"

# The pool's rules have to be ones the current scorer can evaluate: a rule with no registered
# evaluator scores its group 0 without judging the submission while keeping its weight, so an
# older pool reads as a policy failure rather than as an error. `pool.ipynb` leaves such a task
# out of any pool it builds.
DATA="${DATA:-data/officerl_val_96.parquet}"
TASK_CONFIG="${TASK_CONFIG:-examples/office_rl/task_config_docker.yaml}"
N="${N:-1}"
LIMIT="${LIMIT:-}"
CONCURRENCY="${CONCURRENCY:-32}"
LOG_DIR="${LOG_DIR:-.runtime/logs/eval_endpoint/$(date +%Y%m%d_%H%M%S)}"

NIGHTLY_PY="${NIGHTLY_PY:-${CONDA_PREFIX:+$CONDA_PREFIX/bin/python}}"
NIGHTLY_PY="${NIGHTLY_PY:-python3}"

test -f "$DATA"

TEMP_FILES=()
cleanup() {
    [ "${#TEMP_FILES[@]}" -gt 0 ] && rm -f "${TEMP_FILES[@]}"
    return 0
}
trap cleanup EXIT

# --- The sandbox daemon ------------------------------------------------------------------------
# Point explicitly at the local Docker daemon (matching examples/office_rl/runtime_env.yaml).
export DOCKER_HOST="${DOCKER_HOST:-unix:///var/run/docker.sock}"

docker info >/dev/null 2>&1 || {
    echo "Docker daemon is not reachable at $DOCKER_HOST; start Docker first" >&2
    exit 1
}

IMAGE="$("$NIGHTLY_PY" - "$TASK_CONFIG" <<'PY'
import sys, yaml
entries = yaml.safe_load(open(sys.argv[1], encoding="utf-8"))
entries = entries if isinstance(entries, list) else [entries]
print(next(e["sandbox"]["image"] for e in entries if e.get("sandbox", {}).get("image")))
PY
)"
# `pull_policy: never` in the task config, so a missing image fails per-episode rather than once.
docker image inspect "$IMAGE" >/dev/null 2>&1 || {
    echo "sandbox image $IMAGE is not on $DOCKER_HOST; build it (see examples/office_rl/README.md)" >&2
    exit 1
}

# --- The endpoint's side of the task config ----------------------------------------------------
# Two agent settings are right for a policy served on this cluster and wrong for a hosted one, and
# `parallel_infer_api.py` can override the endpoint but neither of these, so they are patched into
# a throwaway copy of the config:
#
# * `tool_images: user_message`, always. The task config leaves a rendered page inside the tool
#   message that asked for it, which the gateway renders in place; a Chat Completions endpoint
#   takes images only on user messages, so the request carries them in one after the tool results.
# * `max_total_tokens`, when MAX_TOTAL_TOKENS is set. The task config asks for 253952 tokens, more
#   than most hosted models will accept.
PATCHED_CONFIG="$(mktemp -t office_rl_task_config.XXXXXX.yaml)"
TEMP_FILES+=("$PATCHED_CONFIG")
"$NIGHTLY_PY" - "$TASK_CONFIG" "$PATCHED_CONFIG" "${MAX_TOTAL_TOKENS:-}" <<'PY'
import sys, yaml
source, target, budget = sys.argv[1], sys.argv[2], sys.argv[3]
entries = yaml.safe_load(open(source, encoding="utf-8"))
for entry in entries if isinstance(entries, list) else [entries]:
    agent = entry.get("agent", {})
    if agent.get("name") == "react":
        agent["tool_images"] = "user_message"
    model = agent.get("model")
    if budget and model is not None:
        model["max_total_tokens"] = int(budget)
yaml.safe_dump(entries, open(target, "w", encoding="utf-8"), sort_keys=False, allow_unicode=True)
PY
TASK_CONFIG="$PATCHED_CONFIG"
if [ -n "${MAX_TOTAL_TOKENS:-}" ]; then
    echo "max_total_tokens overridden to $MAX_TOTAL_TOKENS"
fi

# --- Score -------------------------------------------------------------------------------------
mkdir -p "$LOG_DIR"
echo "scoring ${MODEL} at ${BASE_URL} | pool ${DATA} | n=${N} | concurrency=${CONCURRENCY}"

# `read` is given `allow_images: true` in the task config, so the policy can look at a rendering of
# the document. A model with no vision tower will fail the moment it does; point TASK_CONFIG at a
# copy with that flag off for those.
set +e
BASE_URL="$BASE_URL" API_KEY="${API_KEY:-none}" MODEL="$MODEL" \
    "$NIGHTLY_PY" examples/office_rl/parallel_infer_api.py \
        --data-path "$DATA" \
        --task-config "$TASK_CONFIG" \
        --n "$N" \
        --concurrency "$CONCURRENCY" \
        --log-dir "$LOG_DIR" \
        ${LIMIT:+--limit "$LIMIT"}
STATUS=$?
set -e

# The episodes run `docker run --rm`, so a killed rollout leaves its container behind and the next
# run inherits it. Selecting on the owner tag rather than the image, for the reason
# cleanup_sandboxes.sh gives: every job sharing a daemon runs the same image.
./examples/office_rl/cleanup_sandboxes.sh || true

exit "$STATUS"
