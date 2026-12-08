#!/usr/bin/env bash
# Score one external_bench PPT-Eval run with PPT-Eval's own grader.
#
#   ./score.sh <OfficeRL>/.runtime/external_bench/ppteval/<run> [--retries N] [--slots K ...] [--regrade]
#               [--conversion-mode libreoffice+poppler|online|...]
#
# Results land in <run dir>/score/: summary.json (the numbers to report, per rollout slot and
# across them), r<k>/ (one PPT-Eval results directory per slot, with its benchmark_summary.json and
# the grader's verification_*.json per task), r<k>.log (the grader's output). An interrupted scoring
# resumes where it stopped; --regrade starts over.
#
# Needs ./setup.sh login and ./setup.sh hydrate done once, and secrets.env filled in.
set -euo pipefail
source "$(dirname "$0")/env.sh"
export PPTEVAL_ROOT
exec python "$HERE/score.py" "$@"
