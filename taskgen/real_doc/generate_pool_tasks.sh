#!/usr/bin/env bash
# Generate the tasks of the real-doc pool -- every app and goal count in one taskgen.real_doc
# process, each task on a real file from real_docs/. See pool_generate.py.
#
#   taskgen/real_doc/generate_pool_tasks.sh --dry-run   # print the plan only
#   taskgen/real_doc/generate_pool_tasks.sh             # generate; rerun to resume
set -euo pipefail

export NO_PROXY="${NO_PROXY:+$NO_PROXY,}localhost,127.0.0.1"
export no_proxy="$NO_PROXY"

cd "$(dirname "$0")/../.."

python -m taskgen.real_doc.pool_generate --workers 60 --ramp-seconds 300 --debug "$@"
