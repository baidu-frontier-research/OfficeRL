"""PPT-Eval as an ``external_bench`` pool, laid out the way its CLI-agent harness lays out a task.

PPT-Eval runs Claude Code, Codex and Copilot in a per-task workspace
(``ppteval/environments/cli_workspace_environment.py``) and hands them one fixed prompt
(``ppteval/agents/cli/base.py:CLIAgent._build_prompt``). The episode here gets the same workspace
at ``/workspace``, which is where the agent's shell starts, and the same prompt:

    /workspace/TASK.md                  the goal, as `_build_task_md` writes it
    /workspace/OUTPUT_INSTRUCTIONS.md   `OUTPUT_INSTRUCTIONS_TEMPLATE`, with this task's file names
    /workspace/inputs/<deck>.pptx       the registry's input, hydrated
    /workspace/output/<task_id>.pptx    what is read back and graded

The template and the prompt are read out of the checkout's source rather than copied here, so a
pool built against a newer checkout carries that checkout's wording. ``claude-workspace/CLAUDE.md``
is not included: only the Claude Code configs seed it, and it describes tools this sandbox does not
have. The office_rl system prompt stands where it stands for Claude Code.

The input is the hydrated deck the registry points at (``hydrate_data.py`` writes it after a round
trip through PowerPoint Online), and it must be that file: the grader diffs the output against it by
slide-XML hash, so an episode started from any other copy of the deck is graded against a baseline
it never had. It is referenced rather than copied into the pool -- the checkout sits on storage every
node sees -- and its digest is checked by the task before the episode starts and carried into every
episode record for the scorer to check again.
"""

from __future__ import annotations

import ast
import hashlib
import json
from pathlib import Path

from .pool import make_row

BENCHMARK = "ppteval"
WORKSPACE = "/workspace"


def build_rows(ppteval_root: str | Path) -> list[dict]:
    """One row per task in ``task_registry/tasks.json``, in registry order."""
    root = Path(ppteval_root)
    template = _constant(root / "ppteval/environments/cli_workspace_environment.py", "OUTPUT_INSTRUCTIONS_TEMPLATE")
    prompt = _returned_string(root / "ppteval/agents/cli/base.py", "_build_prompt")
    registry = json.loads((root / "task_registry/tasks.json").read_text(encoding="utf-8"))

    rows = []
    for task_id, task in registry.items():
        source = root / task["file_path"]
        if not source.is_file():
            raise FileNotFoundError(
                f"{source} is missing: hydrate the PPT-Eval inputs first "
                "(examples/external_bench/scoring/ppteval/setup.sh hydrate)"
            )
        output_name = f"{task_id}{source.suffix or '.pptx'}"
        rows.append(
            make_row(
                benchmark=BENCHMARK,
                instance_id=task_id,
                user_message=prompt,
                seed_files={
                    f"{WORKSPACE}/TASK.md": task_md(task_id, task["goal"]).encode("utf-8"),
                    f"{WORKSPACE}/OUTPUT_INSTRUCTIONS.md": template.format(
                        input_filename=source.name, output_filename=output_name
                    ).encode("utf-8"),
                },
                # By reference: the decks run to tens of megabytes and each backs ten tasks.
                host_files={f"{WORKSPACE}/inputs/{source.name}": source},
                collect=[f"{WORKSPACE}/output/{output_name}"],
                difficulty=(task.get("misc") or {}).get("difficulty"),
                record={
                    "input_file": task["file_path"],
                    "input_sha256": hashlib.sha256(source.read_bytes()).hexdigest(),
                },
            )
        )
    return rows


def task_md(task_id: str, goal: str) -> str:
    """``CLIWorkspaceEnvironment._build_task_md``, line for line."""
    return "\n".join(
        [
            f"# Task: {task_id}",
            "",
            "## Goal",
            "",
            goal.strip(),
            "",
            "## I/O contract",
            "",
            "See `OUTPUT_INSTRUCTIONS.md` in this directory for the exact",
            "input and expected output paths. Follow it literally.",
            "",
        ]
    )


def _constant(path: Path, name: str) -> str:
    """A module-level string constant, read without importing the module (and its dependencies)."""
    for node in ast.parse(path.read_text(encoding="utf-8")).body:
        if isinstance(node, ast.Assign) and any(getattr(t, "id", None) == name for t in node.targets):
            return ast.literal_eval(node.value)
    raise LookupError(f"{name} not found in {path}")


def _returned_string(path: Path, function: str) -> str:
    """The string literal a method returns, read the same way."""
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.FunctionDef) and node.name == function:
            for statement in ast.walk(node):
                if isinstance(statement, ast.Return) and statement.value is not None:
                    return ast.literal_eval(statement.value)
    raise LookupError(f"{function} returning a literal not found in {path}")
