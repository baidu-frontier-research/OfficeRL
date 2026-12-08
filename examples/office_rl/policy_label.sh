# A readable, path-safe label for the policy a run used, derived from its checkpoint path or hub id
# so there is nothing to name by hand and nothing to get wrong. Sourced by `eval_checkpoint.sh`
# (which names the trainer run) and `external_bench/eval_bench.sh` (which names the run directory),
# so the two agree on what a policy is called.
#
# The last path component does not identify the policy: a checkpoint's is `huggingface`, under the
# Megatron checkpoint's `model/` and the trainer's `actor/`, and the one above those is
# `global_step_164`, which says when but not what. So walk past them and keep the run name, with the
# step appended because a run holds several. A hub id (`Qwen/Qwen3.5-9B`) keeps its own last
# component.
derive_policy_label() {
    local path="${1%/}" name
    name="$(basename "$path")"
    if [ "$name" = "huggingface" ]; then
        path="$(dirname "$path")"
        name="$(basename "$path")"
    fi
    if [ "$name" = "model" ]; then
        path="$(dirname "$path")"
        name="$(basename "$path")"
    fi
    if [ "$name" = "actor" ]; then
        path="$(dirname "$path")"
        name="$(basename "$path")"
    fi
    case "$name" in
        global_step_*)
            name="$(basename "$(dirname "$path")")_step${name#global_step_}"
            ;;
    esac
    # It becomes a directory name, so anything that is not path-safe becomes an underscore.
    printf '%s' "$name" | tr -c 'A-Za-z0-9._-' '_'
}
