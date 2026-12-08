# This file is sourced by non-interactive Bash processes through BASH_ENV.
# Keep it silent because output would corrupt Agent shell command results.

if [ -n "${TASKGEN_PARENT_BASH_ENV:-}" ] \
    && [ "${TASKGEN_PARENT_BASH_ENV}" != "${BASH_ENV:-}" ] \
    && [ -r "${TASKGEN_PARENT_BASH_ENV}" ]; then
    . "${TASKGEN_PARENT_BASH_ENV}"
fi

if [ -n "${TASKGEN_LIBEXEC_DIR:-}" ]; then
    case ":${PATH}:" in
        *":${TASKGEN_LIBEXEC_DIR}:"*) ;;
        *) PATH="${TASKGEN_LIBEXEC_DIR}:${PATH}" ;;
    esac
    export PATH

    libreoffice() {
        "${TASKGEN_LIBEXEC_DIR}/libreoffice" "$@"
    }

    soffice() {
        "${TASKGEN_LIBEXEC_DIR}/soffice" "$@"
    }

    pdftoppm() {
        "${TASKGEN_LIBEXEC_DIR}/pdftoppm" "$@"
    }

    export -f libreoffice soffice pdftoppm
fi
