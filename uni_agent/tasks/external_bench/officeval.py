"""OmegaUse-OfficeVal as an ``external_bench`` pool, laid out the way its Codex runner lays out a task.

The runner (``officeval_runner/`` of the checkout) copies a task's ``origin_files`` into an empty
``/workspace``, hands the agent ``build_task_prompt(task)``, and afterwards keeps every Office file
under ``/workspace`` that is new or was touched; those files are the submission the verifiers read.
The episode here gets the same workspace, the same prompt and the same rule for what is kept
(``collect_changed``), so the deliverables have no names fixed in advance -- the agent may edit an
input in place or save a new file, as the task asks.

The prompt and the extensions are read out of the checkout's source rather than copied here, so a
pool built against a newer checkout carries that checkout's wording. The instruction is the Chinese
original (``tasks/``), the runner's default; ``language="en"`` takes ``task-en/`` instead.

The dataset is the Hugging Face snapshot at the revision the checkout's ``prepare_dataset.py`` pins,
fetched into a cache on storage every node sees (`prepare_dataset`). Its inputs run to hundreds of
megabytes, so the pool references them by path and digest, like PPT-Eval's decks. There is no golden
file to keep out: the verifiers hold what they check in their own code, in the checkout.
"""

from __future__ import annotations

import ast
import json
from pathlib import Path, PurePosixPath
from types import SimpleNamespace

from .pool import make_row

BENCHMARK = "officeval"
WORKSPACE = "/workspace"
LANGUAGE_DIRECTORIES = {"zh": "tasks", "en": "task-en"}


def prepare_dataset(officeval_root: str | Path, cache_dir: str | Path) -> Path:
    """Fetch the revision the checkout pins into ``cache_dir`` (a Hugging Face hub cache) and return
    its snapshot directory. Idempotent: a cached revision is not fetched again, and the Hub is not
    contacted for it (huggingface_hub >= 1.x lists the tree of a pinned commit online unless told
    ``local_files_only``, so a flaky proxy would fail a snapshot that is already on disk)."""
    from huggingface_hub import snapshot_download
    from huggingface_hub.errors import LocalEntryNotFoundError

    source = Path(officeval_root) / "officeval_runner/prepare_dataset.py"
    kwargs = dict(
        repo_id=_constant(source, "DEFAULT_DATASET_REPO_ID"),
        repo_type="dataset",
        revision=_constant(source, "DEFAULT_DATASET_REVISION"),
        cache_dir=str(cache_dir),
    )
    try:
        return Path(snapshot_download(**kwargs, local_files_only=True))
    except LocalEntryNotFoundError:  # not cached, or known to be partial
        return Path(snapshot_download(**kwargs))


def build_rows(officeval_root: str | Path, dataset_root: str | Path, language: str = "zh") -> list[dict]:
    """One row per task definition in the snapshot, in id order. Needs `prepare_dataset` first."""
    root, dataset = Path(officeval_root), Path(dataset_root)
    prompt = _function(root / "officeval_runner/src/runner.py", "build_task_prompt")
    extensions = sorted(_constant(root / "officeval_runner/src/workspace.py", "OFFICE_EXTENSIONS"))

    rows = []
    for definition in sorted((dataset / LANGUAGE_DIRECTORIES[language]).glob("officeval_*.json")):
        task = json.loads(definition.read_text(encoding="utf-8"))
        task_dir = dataset / "task_files" / task["id"]
        host_files = {}
        for item in task["origin_files"]:
            dest = PurePosixPath(item["dest"])
            if dest.is_absolute() or ".." in dest.parts:
                raise ValueError(f"{definition}: unsafe origin_files dest {item['dest']!r}")
            source = task_dir / dest
            if not source.is_file():
                raise FileNotFoundError(f"{source} is missing: run prepare_dataset first")
            host_files[f"{WORKSPACE}/{dest}"] = source
        rows.append(
            make_row(
                benchmark=BENCHMARK,
                instance_id=task["id"],
                user_message=prompt(SimpleNamespace(instruction=task["instruction"])),
                seed_files={},
                host_files=host_files,
                collect=[],
                collect_changed={"root": WORKSPACE, "extensions": extensions},
                operation_intent=task["operation_intent"],
                domain=task["domain"],
                record={"dataset": str(dataset), "language": language},
            )
        )
    return rows


def _constant(path: Path, name: str):
    """A module-level literal, read without importing the module (and its dependencies)."""
    for node in ast.parse(path.read_text(encoding="utf-8")).body:
        targets = (
            node.targets if isinstance(node, ast.Assign) else [node.target] if isinstance(node, ast.AnnAssign) else []
        )
        if any(getattr(target, "id", None) == name for target in targets) and node.value is not None:
            return ast.literal_eval(node.value)
    raise LookupError(f"{name} not found in {path}")


def _function(path: Path, name: str):
    """A self-contained module-level function, compiled on its own from the module's source. Its
    annotations are dropped, since the names they refer to are not defined here."""
    for node in ast.parse(path.read_text(encoding="utf-8")).body:
        if isinstance(node, ast.FunctionDef) and node.name == name:
            node.returns = None
            for argument in (*node.args.posonlyargs, *node.args.args, *node.args.kwonlyargs):
                argument.annotation = None
            namespace: dict = {}
            exec(compile(ast.Module(body=[node], type_ignores=[]), str(path), "exec"), namespace)
            return namespace[name]
    raise LookupError(f"{name} not found in {path}")
