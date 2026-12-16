#!/usr/bin/env bash
# Score one external_bench OfficeVal run with OmegaUse-OfficeVal's own verifiers.
#
#   ./score.sh <OfficeRL>/.runtime/external_bench/officeval/<run> [--workers N]
#   ./score.sh <OfficeRL>/.runtime/external_bench/officeval/<run> --rescore-com
#   ./score.sh <OfficeRL>/.runtime/external_bench/officeval/<run> --skip-com
#
# Results land in <run dir>/score/: summary.json (completion per rollout slot, across slots, and by
# operation intent and domain), results.jsonl (one line per slot and task), results/r<slot>/<NNN>.json
# (the official numbered result), submissions/r<slot>/ (the submission tree the verifiers read) and
# submissions/inputs/ (the untouched inputs, scored the same way for summary.json's `sanity`).
# Re-running replaces score/ unless --rescore-com is passed.
#
# By default, non-COM verifiers run on Linux and COM-required verifiers run sequentially inside a
# local dockurr/windows (winvm) container over SSH + shared SMB folder + schtasks /it, matching the
# paper's 100-task scoring. Configure winvm via winvm.env (see winvm.env.example), OFFICEVAL_WINVM_*
# env vars, or CLI flags, or pass --skip-com to run Linux-only without winvm.
#
# Run with the bench-officeval conda environment (requirements.txt) activated.
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
[ "${CONDA_DEFAULT_ENV:-}" = bench-officeval ] || { echo "conda activate bench-officeval first" >&2; exit 1; }
if [ -f "$HERE/winvm.env" ]; then
    set -a
    # shellcheck disable=SC1091
    source "$HERE/winvm.env"
    set +a
fi
exec python "$HERE/score.py" "$@"
