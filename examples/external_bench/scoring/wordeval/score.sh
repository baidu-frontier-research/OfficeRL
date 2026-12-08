#!/usr/bin/env bash
# Score one external_bench WordEval run with WordEval's own evaluator, which needs Windows and
# desktop Microsoft Word (Word COM). Two steps here, the evaluation itself in between on Windows:
#
#   ./score.sh export    <OfficeRL>/.runtime/external_bench/wordeval/<run>
#       -> <run dir>/score/predictions/r<slot>/{atomic,compositional}/<case_id>/pred.docx, and
#          score/episodes.jsonl (every episode, its status, the digest of what was exported)
#   (Windows)  .\evaluate.ps1 -WordEval <WordEval checkout> -Predictions <copied predictions dir>
#       -> results\r<slot>.json, the official report per slot; copy them to <run dir>/score/results/
#   ./score.sh summarize <OfficeRL>/.runtime/external_bench/wordeval/<run>
#       -> score/summary.json (official pass_rate per slot and track, group macro, mean over slots,
#          by behavior), score/results.jsonl (one verdict per slot and case)
#
# export replaces score/. Needs only python3 (standard library) on this side.
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
exec python3 -I "$HERE/score.py" "$@"
