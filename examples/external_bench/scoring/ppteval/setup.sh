#!/usr/bin/env bash
# One-time setup for scoring PPT-Eval: OneDrive login, then input hydration.
#
#   ./setup.sh login     interactive device-code login; prints a URL and a code to enter in a
#                        browser, then keeps the token in ~/.ppteval/token_cache.bin
#   ./setup.sh hydrate   uploads the 12 source decks to OneDrive, opens each in PowerPoint Online
#                        and writes the resulting <deck>.pptx and slide-image <deck>.zip into the
#                        checkout's data/files/PowerPoint -- the files the registry and the grader use
#   ./setup.sh check     reports what is and is not in place
#
# The source decks are downloaded beforehand into the checkout's data/source_decks/ (from its
# data/files/PowerPoint/files.txt). Hydrating again re-captures them through PowerPoint Online,
# which is not guaranteed to produce the same bytes: a pool built before a re-hydration no longer
# matches the grader's baseline, and score.sh refuses such a run.
set -euo pipefail
source "$(dirname "$0")/env.sh"
cd "$PPTEVAL_ROOT"

case "${1:-}" in
    login)
        PPTEVAL_ALLOW_DEVICE_FLOW=1 exec python -m ppteval.utils.onedrive login
        ;;
    hydrate)
        exec python hydrate_data.py \
            --local-folder data/source_decks \
            --output-dir data/files/PowerPoint \
            --allow-data-dir
        ;;
    check)
        echo "checkout:   $PPTEVAL_ROOT @ $(git rev-parse --short HEAD)"
        echo "judge:      ${RUBRIC_DEFAULT_LLM:-unset}"
        echo "CLIENT_ID:  ${CLIENT_ID:+set}${CLIENT_ID:-MISSING}"
        echo "ANTHROPIC_API_KEY: ${ANTHROPIC_API_KEY:+set}${ANTHROPIC_API_KEY:-MISSING}"
        test -f ~/.ppteval/token_cache.bin && echo "token cache: present" || echo "token cache: MISSING (./setup.sh login)"
        python - <<'PY'
import json, pathlib
registry = json.loads(pathlib.Path("task_registry/tasks.json").read_text())
decks = sorted({task["file_path"] for task in registry.values()})
for deck in decks:
    pptx, zip_ = pathlib.Path(deck), pathlib.Path(deck).with_suffix(".zip")
    print(f"{'ok ' if pptx.is_file() and zip_.is_file() else 'MISSING'} {deck}")
PY
        ;;
    *)
        sed -n '2,17p' "$0"; exit 1 ;;
esac
