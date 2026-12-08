#!/usr/bin/env bash
# Generate the tasks of the RL pool on synthetic initial documents -- every app and goal count in one
# taskgen.synth_doc process, sharing one worker pool so the batch drains once. See pool_generate.py.
#
#   taskgen/synth_doc/generate_pool_tasks.sh --dry-run   # print the plan only
#   taskgen/synth_doc/generate_pool_tasks.sh             # generate; rerun to resume
set -euo pipefail

export NO_PROXY="${NO_PROXY:+$NO_PROXY,}localhost,127.0.0.1"
export no_proxy="$NO_PROXY"

cd "$(dirname "$0")/../.."

python -m taskgen.synth_doc.pool_generate --workers 60 --ramp-seconds 300 --debug "$@"
