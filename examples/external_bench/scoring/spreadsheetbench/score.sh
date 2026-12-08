#!/usr/bin/env bash
# Score one external_bench SpreadsheetBench run with the benchmark's own code.
#
#   ./score.sh <OfficeRL>/.runtime/external_bench/spreadsheetbench/<run>
#
# Results land in <run dir>/score/: summary.json (the numbers to report), results.jsonl (one line
# per episode), recalc/ (the recalculated copies the comparison read). Re-running replaces score/.
#
# Needs: the bench-ssb conda environment activated (requirements.txt: what the official
# evaluation.py imports), docker with the rollout image, and the official checkout with Verified
# extracted under data/.
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
[ "${CONDA_DEFAULT_ENV:-}" = bench-ssb ] || { echo "conda activate bench-ssb first" >&2; exit 1; }
exec python "$HERE/score.py" "$@"
