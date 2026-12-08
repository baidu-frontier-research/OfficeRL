#!/usr/bin/env bash
# Score a checkpoint on a pool, through the same stack the RL arms roll out with.
#
#   examples/office_rl/eval_checkpoint.sh Qwen/Qwen3.5-9B
#   examples/office_rl/eval_checkpoint.sh \
#       .runtime/ckpts/<project>/<run>/global_step_<n>/actor/model/huggingface
#
# What tells two runs apart is derived from the checkpoint itself, so there is nothing to name and
# nothing to get wrong. The two above land in
#
#   .runtime/logs/<project>/officerl_9b_eval_Qwen3.5-9B_<run id>/
#   .runtime/logs/<project>/officerl_9b_eval_<run>_step<n>_<run id>/
#
# This is a thin wrapper over `submit.sh officerl_9b_eval`: it exists so the checkpoint is
# positional rather than a Hydra override to retype, so the directory says which policy produced
# it, and so a path typo fails here instead of after the engines have come up. Anything else --
# the pool, the rollout count -- is a Hydra override and beats the config:
#
#   examples/office_rl/eval_checkpoint.sh <ckpt> \
#       data.val_files=$PWD/data/other_pool.parquet \
#       data.train_files=$PWD/data/other_pool.parquet \
#       actor_rollout_ref.rollout.val_kwargs.n=8
#
# Read `val-core/<data_source>/reward/mean@n` out of the two runs and compare those. See
# `configs/officerl_9b_eval.yaml` for why the mean rather than the all-rules-passed rate.
#
# `CONFIG` picks a config that composes on top of officerl_9b_eval, for a pass that rolls out the same
# way but runs a different task -- `officerl_9b_external_bench_eval`, the external office benchmarks,
# which examples/external_bench/eval_bench.sh sets.

set -xeuo pipefail

REPO_ROOT="$(git rev-parse --show-toplevel)"
cd "$REPO_ROOT"

MODEL_PATH=${1:?usage: $0 <checkpoint path or hf id> [hydra overrides...]}
shift

# A path is anything starting with `.` or `/`; everything else is a hub id (`Qwen/Qwen3.5-9B`,
# which also has a slash in it) and is left to the engine to resolve. A path is checked here rather
# than in the engine because the engines take minutes to come up and every node reports the
# failure once.
case "$MODEL_PATH" in
    .*|/*)
        test -d "$MODEL_PATH" || { echo "no such directory: $MODEL_PATH" >&2; exit 1; }
        test -f "$MODEL_PATH/config.json" || {
            echo "$MODEL_PATH holds no config.json; a checkpoint is the huggingface/ tree" \
                 "under its global_step_N/, not the step directory itself" >&2
            exit 1
        }
        # Ray unpacks the working directory somewhere else, so a relative path would not resolve
        # on the far side.
        MODEL_PATH="$(cd "$MODEL_PATH" && pwd)"
        ;;
esac

# The part of the path that identifies the policy comes from `derive_policy_label`, shared with
# `external_bench/eval_bench.sh` so a checkpoint names its trainer run and its benchmark run
# directory the same way.
source "$REPO_ROOT/examples/office_rl/policy_label.sh"

# `LABEL` is the escape hatch for the case the path cannot name: two checkpoints whose directories
# happen to agree, or a scratch copy whose path says nothing.
LABEL="${LABEL:-$(derive_policy_label "$MODEL_PATH")}"

# The stamp keeps two runs on one checkpoint apart, the same way `submit.sh` stamps every pass.
export UNI_AGENT_RUN_ID="${UNI_AGENT_RUN_ID:-$(date +%Y%m%d_%H%M%S)}"

CONFIG="${CONFIG:-officerl_9b_eval}"

# The run name defaults to `${CONFIG}_${LABEL}`, so a bare eval reads as the config and the policy.
# A caller that composes a task onto this config can name the run itself through `EXPERIMENT_NAME`:
# `external_bench/eval_bench.sh` does, so a benchmark pass reads as the benchmark and the policy
# rather than repeating the long config name (which already duplicates the model in the project).
EXPERIMENT_NAME="${EXPERIMENT_NAME:-${CONFIG}_${LABEL}}"

exec ./examples/office_rl/submit.sh "$CONFIG" \
    "actor_rollout_ref.model.path=${MODEL_PATH}" \
    "trainer.experiment_name=${EXPERIMENT_NAME}" \
    "$@"
