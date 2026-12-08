# Sourced by setup.sh and score.sh: where things are, and the environment PPT-Eval runs under.
# Both run with the bench-ppteval conda environment (requirements.lock.txt) activated.
HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
[ "${CONDA_DEFAULT_ENV:-}" = bench-ppteval ] || { echo "conda activate bench-ppteval first" >&2; exit 1; }
# Deck-to-screenshot renders land in tempfile.mkdtemp() dirs (~25 MB each, thousands per pass);
# /tmp sits on a small root partition that filled once already, so default temp to the repo's
# runtime dir on the data disk. An explicit TMPDIR still wins.
export TMPDIR="${TMPDIR:-$(cd "$HERE/../../../" && pwd)/.runtime/tmp}"
mkdir -p "$TMPDIR"
# soffice probes OpenCL at startup and each process holds a ~400 MiB CUDA context on NVIDIA hosts;
# scoring renders headless on CPU anyway.
export SAL_DISABLE_OPENCL=1
# The checkout pinned as a submodule.
PPTEVAL_ROOT="$(cd "$HERE/../../../../third_party/ppteval" && pwd)"

test -f "$HERE/secrets.env" || { echo "copy $HERE/secrets.env.example to secrets.env and fill it in" >&2; exit 1; }
set -a
# shellcheck disable=SC1091
source "$HERE/secrets.env"
set +a
[ -n "${ANTHROPIC_BASE_URL:-}" ] || unset ANTHROPIC_BASE_URL
# litellm sends OPENAI_API_KEY / OPENAI_BASE_URL with every call whatever the provider, so an
# Anthropic judge would get the wrong key and endpoint if either were set.
unset OPENAI_API_KEY OPENAI_BASE_URL
# A long unattended scoring pass must fail on an expired token, not block on a login prompt.
export PPTEVAL_ALLOW_DEVICE_FLOW="${PPTEVAL_ALLOW_DEVICE_FLOW:-0}"

if [ -e "$PPTEVAL_ROOT/.env" ]; then
    echo "$PPTEVAL_ROOT/.env exists; run_benchmark loads it with override=True, which would replace" \
         "the judge and credentials set here. Move it away." >&2
    exit 1
fi
