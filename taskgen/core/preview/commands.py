"""The managed preview an agent runs on its own Office file: the two commands a prompt hands it, the shell
environment that makes them reach the task's preview broker and nothing else.

An agent's shell reaches LibreOffice and pdftoppm only through the logical names in libexec/, which forward
each request to the broker (broker.py); the real executables are denied by path. The broker serves the pages
into _generator_preview/<review_id>/ in the agent's workspace.
"""

from __future__ import annotations

import os
import shlex
from pathlib import Path
from typing import Mapping

LIBREOFFICE_LIBEXEC_DIR = Path(__file__).with_name("libexec")
LIBREOFFICE_SHELL_ENV = LIBREOFFICE_LIBEXEC_DIR / "taskgen-shell-env.sh"
LIBREOFFICE_SANDBOX_EXCLUDED_COMMANDS = (
    "libreoffice",
    "libreoffice *",
    "soffice",
    "soffice *",
    "pdftoppm",
    "pdftoppm *",
)
MANAGED_PREVIEW_DIRECT_EXECUTABLES = (
    "/bin/libreoffice",
    "/usr/bin/libreoffice",
    "/usr/lib/libreoffice/program/soffice",
    "/usr/lib/libreoffice/program/soffice.bin",
    "/bin/pdftoppm",
    "/usr/bin/pdftoppm",
)
GENERATOR_PREVIEW_DIR_NAME = "_generator_preview"
GENERATOR_PREVIEW_MAX_CYCLES = 10


def managed_libreoffice_environment(
    *, inherited: Mapping[str, str] | None = None, timeout_seconds: int, broker_directory: Path
) -> dict[str, str]:
    """The environment overrides that put the managed preview commands first on an agent shell's PATH and point them at the broker."""
    source = os.environ if inherited is None else inherited
    overrides = {
        "BASH_ENV": str(LIBREOFFICE_SHELL_ENV),
        "TASKGEN_LIBEXEC_DIR": str(LIBREOFFICE_LIBEXEC_DIR),
        "TASKGEN_LIBREOFFICE_TIMEOUT_SECONDS": str(timeout_seconds),
        "TASKGEN_LIBREOFFICE_BROKER_DIR": str(broker_directory),
        "PATH": os.pathsep.join((str(LIBREOFFICE_LIBEXEC_DIR), source.get("PATH", os.defpath))),
    }
    if source.get("BASH_ENV") and source["BASH_ENV"] != str(
        LIBREOFFICE_SHELL_ENV
    ):  # the shell env script sources the one it displaces
        overrides["TASKGEN_PARENT_BASH_ENV"] = source["BASH_ENV"]
    return overrides


def managed_preview_commands(*, workspace: Path, office_file: Path, review_id: str) -> tuple[str, str]:
    """The managed LibreOffice and pdftoppm commands for one bound Agent preview, with the directories the broker serves
    them into, _generator_preview/<review_id>/staging and /preview, made ready. The agent can write the workspace, so a link
    planted there is refused rather than followed."""
    review_root = workspace.resolve() / GENERATOR_PREVIEW_DIR_NAME / review_id
    for path in (review_root.parent, review_root, review_root / "staging", review_root / "preview"):
        if path.is_symlink():
            raise ValueError(f"preview path must not be a symbolic link: {path}")
        path.mkdir(exist_ok=True)
    return (
        shlex.join(
            [
                "libreoffice",
                "--headless",
                "--norestore",
                "--nofirststartwizard",
                "--convert-to",
                "pdf",
                "--outdir",
                ".",
                office_file.name,
            ]
        ),
        shlex.join(["pdftoppm", "-png", "-r", "144", f"{office_file.stem}.pdf", "page"]),
    )


def generator_preview_prompt_block(render_command: str, preview_command: str, *, review_goal: str) -> str:
    """Describe the bounded visual loop owned entirely by the Generator."""
    return f"""
Generator visual self-review (use at most {GENERATOR_PREVIEW_MAX_CYCLES} iterations in this Agent turn):
Use the exact logical file names in these commands. Python owns the physical Office file, review id,
staging directory, and preview directory. Never add an absolute path, replace `.`, change either
logical file name, or access `_generator_preview` directly.
1. After creating or changing the Office file, run this exact managed native LibreOffice command
   as one standalone Bash call:
   `{render_command}`
2. When it succeeds, run this exact managed native pdftoppm command as a separate Bash call:
   `{preview_command}`
   Python maps the logical names to the assigned physical paths, removes stale preview pages,
   rasterizes into the assigned preview directory, and prints every generated `page-*.png` path.
   Open every printed page with Read or the native image-view tool.
3. Inspect every page, sheet, or slide yourself for blank output, overlap, clipping, unreadable
   text, missing objects, broken layout, content mismatch, and material style drift. If a concrete
   defect remains, modify the Office file and repeat both commands. Stop early when no useful
   adjustment remains; the {GENERATOR_PREVIEW_MAX_CYCLES}-iteration limit is your turn budget, not an
   acceptance rule enforced by Python.
4. These commands only render the file and make its pages viewable. They do not inspect Office
   structure, image provenance, scorer rules, or acceptance. Do not describe their output as a
   pass or verification.
5. Use the most recent successful preview as the final visual review. If either command is
   unavailable or fails, report the limitation truthfully and submit the best candidate to the
   outer validation flow.

Self-review goal:
{review_goal}
""".strip()
