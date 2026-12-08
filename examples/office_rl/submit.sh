#!/usr/bin/env bash
# Submit one OfficeRL training config to Ray.
#
#   examples/office_rl/submit.sh officerl_9b_dppo_tv
#   examples/office_rl/submit.sh officerl_9b_dppo_tv trainer.save_freq=5
#
# Everything that parameterises a run lives in examples/office_rl/configs/<name>.yaml. This
# script holds only what a YAML cannot express: the cuDNN library paths Transformer Engine
# needs, the Ray runtime-env JSON, and the submit itself.
#
# Trailing arguments are forwarded as Hydra overrides and beat the YAML -- right for a throwaway
# probe, wrong for anything you intend to compare.
#
# Submitting first removes this trainer's leftover sandbox containers, running ones included, so
# it waits until Ray has no unfinished job, however the last one ended. Submits can therefore be
# queued back to back (`submit.sh a; submit.sh b`, or one `tsp` entry each). FORCE_SUBMIT=1 skips
# the wait, for when you know the other job is not using this trainer's sandboxes.
#
# The Ray job is named `<config>_<run id>` (override with SUBMISSION_ID), so
# `ray job status|logs|stop <id>` find it directly. The console output is also kept in
# .runtime/submit_logs/<id>.log. Ctrl-C only ends the log tail; the job keeps running.

set -xeuo pipefail

REPO_ROOT="$(git rev-parse --show-toplevel)"
cd "$REPO_ROOT"  # Ray packages the CWD, so this must run from the repo root.

CONFIG_NAME=${1:?usage: $0 <config-name> [hydra overrides...]}
shift
CONFIG_DIR=${CONFIG_DIR:-examples/office_rl/configs}
test -f "${CONFIG_DIR}/${CONFIG_NAME}.yaml"

NIGHTLY_PY="${NIGHTLY_PY:-${CONDA_PREFIX:+$CONDA_PREFIX/bin/python}}"
NIGHTLY_PY="${NIGHTLY_PY:-python3}"

# A run's log and checkpoint directories are named after `trainer.experiment_name`, so a config
# naming itself anything else leaves directories nothing maps back to a file. Checked on the file
# itself, not the resolved config: a Hydra override (eval_checkpoint.sh appends a label) still wins.
"$NIGHTLY_PY" - "${CONFIG_DIR}/${CONFIG_NAME}.yaml" "$CONFIG_NAME" <<'PY'
import sys

import yaml

path, config_name = sys.argv[1:]
with open(path, encoding="utf-8") as config_file:
    name = (yaml.safe_load(config_file).get("trainer") or {}).get("experiment_name")
if name != config_name:
    sys.exit(f"{path}: trainer.experiment_name is {name!r}; it must be the file name, {config_name!r}")
PY

NIGHTLY_SITE="$("$NIGHTLY_PY" -c \
  'import sysconfig; print(sysconfig.get_paths()["purelib"])')"
CUDNN_ROOT="$NIGHTLY_SITE/nvidia/cudnn"
export CUDNN_PATH="$CUDNN_ROOT"
export LD_LIBRARY_PATH="$CUDNN_ROOT/lib:$NIGHTLY_SITE/nvidia/nvjitlink/lib${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}"

"$NIGHTLY_PY" -c '
import torch
from transformer_engine.pytorch.utils import get_cudnn_version

te_version = get_cudnn_version()
torch_version = torch.backends.cudnn.version()
print(f"Transformer Engine cuDNN: {te_version}; PyTorch cuDNN: {torch_version}")
assert te_version >= (9, 19, 0), f"Transformer Engine loaded unsupported cuDNN: {te_version}"
assert torch_version is not None and torch_version >= 91900, (
    f"PyTorch loaded unsupported cuDNN: {torch_version}"
)
'

set +x
SWANLAB_API_KEY="${SWANLAB_API_KEY:-$("$NIGHTLY_PY" - <<'PY'
import netrc
import os
from pathlib import Path

# Where `swanlab login` writes the key on this node.
config_dir = os.environ.get("SWANLAB_CONFIG_DIR") or Path.home() / ".swanlab"
try:
    auth = netrc.netrc(Path(config_dir) / ".netrc").authenticators("https://api.swanlab.cn")
except (OSError, netrc.NetrcParseError):
    auth = None
print(auth[2] if auth and auth[2] else "")
PY
)}"
export SWANLAB_API_KEY
test -n "$SWANLAB_API_KEY" || {
    echo "no SwanLab API key: export SWANLAB_API_KEY, or run 'swanlab login' on this node" >&2
    exit 1
}
set -x

# Which trainer owns the sandbox containers this run creates. Several trainers share one Docker
# daemon, so cleanup selects on this rather than on the image they all have in common.
UNI_AGENT_OWNER="$("$NIGHTLY_PY" -c 'from uni_agent.sandbox.docker import _owner_tag; print(_owner_tag())')"

# The nodes of the Ray cluster, comma-separated. Set TRAINER_NODES for multi-node jobs,
# or leave unset to prepare only the local machine:
#
#   TRAINER_NODES=10.0.0.11,10.0.0.12 TRAINER_SSH_USER=$USER examples/office_rl/submit.sh <config>
TRAINER_NODES=${TRAINER_NODES:-localhost}

# Whether `host` names this machine, which runs the step itself rather than over ssh.
is_local_node() {
    local host="$1"
    case "$host" in
        localhost|127.0.0.1|"$(hostname)"|"$(hostname -f 2>/dev/null)") return 0 ;;
    esac
    hostname -I 2>/dev/null | tr ' ' '\n' | grep -qxF "$host"
}

# Both steps below are per-node: verify the Docker daemon and sandbox image, and clean up any
# leftover sandbox containers owned by this trainer after an abrupt `ray stop`. `UNI_AGENT_OWNER`
# is passed explicitly so remote nodes match the submitting trainer's tag.
run_on_trainer() {
    local host="$1"; shift
    if is_local_node "$host"; then
        bash -c "$*"
    else
        ssh -o BatchMode=yes -o ConnectTimeout=15 -p "${SSHD_PORT:-22}" \
            -i "${TRAINER_SSH_KEY:-${HOME}/.ssh/id_rsa}" "${TRAINER_SSH_USER:-root}@${host}" "$*"
    fi
}

active_jobs() {
    "$NIGHTLY_PY" -c '
from ray.job_submission import JobSubmissionClient
for job in JobSubmissionClient().list_jobs():
    if not job.status.is_terminal():
        print(job.submission_id or job.job_id, job.status.value)
'
}
if [ "${FORCE_SUBMIT:-0}" != 1 ]; then
    set +x
    LAST_ACTIVE=""
    while true; do
        ACTIVE_JOBS="$(active_jobs)"  # a failed query stops the submit rather than reading as idle
        [ -z "$ACTIVE_JOBS" ] && break
        if [ "$ACTIVE_JOBS" != "$LAST_ACTIVE" ]; then
            echo "$(date '+%F %T') waiting for Ray to finish before cleaning up (Ctrl-C to give up):"
            echo "$ACTIVE_JOBS"
            LAST_ACTIVE="$ACTIVE_JOBS"
        fi
        sleep 60
    done
    set -x
fi

SANDBOX_TASK_CONFIG="${TASK_CONFIG:-examples/office_rl/task_config_docker.yaml}"
SANDBOX_IMAGE="$("$NIGHTLY_PY" - "$SANDBOX_TASK_CONFIG" <<'PY'
import sys, yaml
entries = yaml.safe_load(open(sys.argv[1], encoding="utf-8"))
entries = entries if isinstance(entries, list) else [entries]
print(next(e["sandbox"]["image"] for e in entries if e.get("sandbox", {}).get("image")))
PY
)"

for TRAINER in ${TRAINER_NODES//,/ }; do
    echo "=== ${TRAINER}: sandbox daemon ==="
    run_on_trainer "$TRAINER" \
        "DOCKER_HOST='${DOCKER_HOST:-unix:///var/run/docker.sock}' docker image inspect '${SANDBOX_IMAGE}' >/dev/null 2>&1" || {
        echo "Docker daemon unavailable or sandbox image '${SANDBOX_IMAGE}' missing on ${TRAINER}; build/load it first (see examples/office_rl/README.md)" >&2
        exit 1
    }
    run_on_trainer "$TRAINER" \
        "cd '${REPO_ROOT}' && NIGHTLY_PY='${NIGHTLY_PY}' UNI_AGENT_OWNER='${UNI_AGENT_OWNER}' ./examples/office_rl/cleanup_sandboxes.sh"
done

# Which submit of this config the session dumps belong to. `log_dir` derives from
# `experiment_name`, so without this two passes under one name share a `step_0/`. Carries the
# time, not just the date. Override it to name a run; it is a directory name, so keep it
# path-safe:
#
#   UNI_AGENT_RUN_ID=my_run examples/office_rl/submit.sh officerl_9b_dppo_tv
UNI_AGENT_RUN_ID=${UNI_AGENT_RUN_ID:-$(date +%Y%m%d_%H%M%S)}

SUBMISSION_ID=${SUBMISSION_ID:-${CONFIG_NAME}_${UNI_AGENT_RUN_ID}}
# The screen scrollback and Ray's own copy under /tmp/ray are both gone after a restart.
CONSOLE_LOG="${REPO_ROOT}/.runtime/submit_logs/${SUBMISSION_ID}.log"
mkdir -p "$(dirname "$CONSOLE_LOG")"

RUNTIME_ENV=${RUNTIME_ENV:-"examples/office_rl/runtime_env.yaml"}

# The merged runtime env goes to Ray as a file, not --runtime-env-json: it carries the SwanLab
# key, and an argument under `set -x` lands in the console log and in a shared process table.
RUNTIME_ENV_FILE="$(mktemp -t officerl-runtime-env.XXXXXX)"
trap 'rm -f "$RUNTIME_ENV_FILE"' EXIT

"$NIGHTLY_PY" - "$RUNTIME_ENV" "$CUDNN_PATH" "$LD_LIBRARY_PATH" "$REPO_ROOT" "$UNI_AGENT_OWNER" "$UNI_AGENT_RUN_ID" > "$RUNTIME_ENV_FILE" <<'PY'
import json
import os
import sys

import yaml

runtime_env_path, cudnn_path, ld_library_path, repo_root, uni_agent_owner, uni_agent_run_id = sys.argv[1:]
with open(runtime_env_path, encoding="utf-8") as f:
    runtime_env = yaml.safe_load(f) or {}
runtime_env.setdefault("env_vars", {})

runtime_env["env_vars"].update(
    {
        "CUDNN_PATH": cudnn_path,
        "LD_LIBRARY_PATH": ld_library_path,
        # The ranks inherit the raylet's PATH, which may lack /usr/local/bin where `docker`
        # lives; sandbox code invokes it by name. Pass the submitting shell's PATH through.
        "PATH": os.environ["PATH"],
        # What `${oc.env:REPO_ROOT}` in the configs anchors to. It cannot be derived on the far
        # side: Ray runs the driver inside its own unpacked copy of the working directory.
        "REPO_ROOT": repo_root,
        # The ranks are Ray workers and inherit the raylet's environment, not the
        # submitting shell's, so the owner tag has to travel with the job.
        "UNI_AGENT_OWNER": uni_agent_owner,
        # Travels for the same reason: the framework actor that writes the session dumps is a
        # Ray actor, and it resolves `log_dir` from the config in its own process.
        "UNI_AGENT_RUN_ID": uni_agent_run_id,
        # `external_bench`'s `eval_bench.sh` sets this to the readable `<policy>_<run id>` name of
        # the run directory its episodes land in; the rollout task reads it on the far side. Empty
        # for every other pass, which leaves the task on its run-id default.
        "UNI_AGENT_RUN_NAME": os.environ.get("UNI_AGENT_RUN_NAME", ""),
        # Read from this process rather than argv so the key is not in the trace `set -x` prints.
        # Empty under a non-cloud SWANLAB_MODE: the trainer's `swanlab.login()` only runs with a
        # key, a local-mode init needs none, and login() is the call that dies when
        # api.swanlab.cn is down.
        "SWANLAB_API_KEY": (
            os.environ["SWANLAB_API_KEY"]
            if os.environ.get("SWANLAB_MODE", "cloud") == "cloud"
            else ""
        ),
        # Lets a pass run while api.swanlab.cn is down: SWANLAB_MODE=local keeps the run's
        # metrics under SWANLAB_LOG_DIR (./swanlog on the worker by default) for a later sync.
        "SWANLAB_MODE": os.environ.get("SWANLAB_MODE", "cloud"),
        "SWANLAB_LOG_DIR": os.environ.get("SWANLAB_LOG_DIR", "swanlog"),
        # Nothing can type an answer into a rank. This turns swanlab's login prompt -- the one that
        # hung two submits -- into an immediate error, whatever else goes missing later.
        "SWANLAB_INTERACTIVE": "false",
    }
)
print(json.dumps(runtime_env))
PY

# Unbuffered because stdout is now a pipe: the log tail on the screen stays live.
PYTHONUNBUFFERED=1 ray job submit --submission-id "$SUBMISSION_ID" --runtime-env "$RUNTIME_ENV_FILE" \
    -- env RAY_OVERRIDE_JOB_RUNTIME_ENV=1 \
    python3 -m verl.trainer.main_ppo \
    --config-dir "${CONFIG_DIR}" \
    --config-name "${CONFIG_NAME}" \
    "$@" 2>&1 | tee -a "$CONSOLE_LOG"
