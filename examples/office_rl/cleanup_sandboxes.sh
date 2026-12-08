#!/usr/bin/env bash
# Remove the sandbox containers this trainer left on the shared Docker host.
#
#   examples/office_rl/cleanup_sandboxes.sh            # remove this trainer's leftovers
#   examples/office_rl/cleanup_sandboxes.sh --dry-run  # list them and stop
#   UNI_AGENT_OWNER=job-xxxx-trainer-1 examples/office_rl/cleanup_sandboxes.sh
#
# Run it after `ray stop`, which kills the ranks before DockerSandbox.stop() runs and so
# leaves the `docker run --rm` containers behind.
#
# Selects on the uni-agent.owner label rather than the image: trainers sharing one daemon all
# run the same image, so an image filter would `rm -f` another trainer's live sandboxes.

set -euo pipefail

REPO_ROOT="$(git rev-parse --show-toplevel)"
cd "$REPO_ROOT"

DRY_RUN=0
case "${1:-}" in
    --dry-run) DRY_RUN=1 ;;
    "") ;;
    *) echo "usage: $0 [--dry-run]" >&2; exit 2 ;;
esac

# Same endpoint the ranks use (runtime_env.yaml): this node's own daemon, so this cleans the
# node it runs on and no other. `submit.sh` runs it once per trainer.
export DOCKER_HOST="${DOCKER_HOST:-unix:///var/run/docker.sock}"

# Derived by the helper that does the stamping, so the two cannot drift apart.
NIGHTLY_PY="${NIGHTLY_PY:-${CONDA_PREFIX:+$CONDA_PREFIX/bin/python}}"
NIGHTLY_PY="${NIGHTLY_PY:-python3}"
OWNER_FILTER="$("$NIGHTLY_PY" -c \
    'from uni_agent.sandbox.docker import OWNER_LABEL, _owner_tag; print(f"{OWNER_LABEL}={_owner_tag()}")')"

readarray -t CONTAINERS < <(docker ps -aq --filter "label=${OWNER_FILTER}")

if [ "${#CONTAINERS[@]}" -eq 0 ]; then
    echo "No sandbox containers match ${OWNER_FILTER}."
    exit 0
fi

docker ps -a --filter "label=${OWNER_FILTER}" \
    --format 'table {{.ID}}\t{{.Names}}\t{{.Status}}\t{{.CreatedAt}}'

if [ "$DRY_RUN" -eq 1 ]; then
    echo "--dry-run: leaving ${#CONTAINERS[@]} container(s) alone."
    exit 0
fi

printf '%s\n' "${CONTAINERS[@]}" | xargs -r docker rm -f >/dev/null
echo "Removed ${#CONTAINERS[@]} container(s) matching ${OWNER_FILTER}."

# What the old image-wide filter would have destroyed along with them.
SPARED="$(docker ps -aq --filter "label=uni-agent.owner" | wc -l)"
echo "Left ${SPARED} sandbox container(s) belonging to other trainers untouched."
