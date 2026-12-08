#!/usr/bin/env bash
# Score one external_bench OfficeVal run with OmegaUse-OfficeVal's own verifiers.
#
#   ./score.sh <OfficeRL>/.runtime/external_bench/officeval/<run> [--workers N]
#
# Results land in <run dir>/score/: summary.json (completion per rollout slot, across slots, and by
# operation intent and domain), results.jsonl (one line per slot and task), results/r<slot>/<NNN>.json
# (the official numbered result), submissions/r<slot>/ (the submission tree the verifiers read) and
# submissions/inputs/ (the untouched inputs, scored the same way for summary.json's `sanity`).
# Re-running replaces score/.
#
# Run with the bench-officeval conda environment (requirements.txt) activated.
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
[ "${CONDA_DEFAULT_ENV:-}" = bench-officeval ] || { echo "conda activate bench-officeval first" >&2; exit 1; }
exec python "$HERE/score.py" "$@"
