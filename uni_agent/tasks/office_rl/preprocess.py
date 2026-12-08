"""Convert generated OfficeRL tasks into Uni-Agent Parquet rows.

Example::

    python -m uni_agent.tasks.office_rl.preprocess \
        --generation-root .runtime/taskgen/rl_200x4_20260915-2043
"""

from __future__ import annotations

import argparse
import base64
import json
import re
from pathlib import Path, PurePosixPath

_RULE_ID_SUBS = [
    (re.compile(r"^goal:intent-(\d+)/assertion:(\d+)$"), r"goal-\1/rule:\2"),
    (re.compile(r"^guard:intent-(\d+)-preserve-(\d+)/assertion:(\d+)$"), r"guard:goal-\1-preserve-\2/rule:\3"),
]


def _canonical_rule_ids(officerl_rules_task: dict) -> dict:
    """Rule ids in canonical ``goal-N/rule:M`` form, from a run old enough to write ``goal:intent-N/assertion:M``."""
    for block in (officerl_rules_task.get("rules") or {}).values():
        for group in block if isinstance(block, list) else block.get("groups") or []:
            for rule in group.get("rules") or []:
                for pattern, repl in _RULE_ID_SUBS:
                    rule["id"] = pattern.sub(repl, str(rule.get("id") or ""))
    for guards in (officerl_rules_task.get("preservation_guards") or {}).values():
        for rule in guards.get("rules") or []:
            for pattern, repl in _RULE_ID_SUBS:
                rule["id"] = pattern.sub(repl, str(rule.get("id") or ""))
    return officerl_rules_task


USER_PROMPT = """
<uploaded_files>
{uploaded_files}
</uploaded_files>

<target_file>
/workspace/{target_name}
</target_file>

<task_instruction>
{instruction}
</task_instruction>

Use the uploaded files as source material. Make the requested changes in place in
`/workspace/{target_name}`, creating that file only if it does not already exist,
and leave every other part of it unchanged. The finished document must be at that
path before you finish.
""".strip()


def _build_seed_files(root: Path, task: dict, target_name: str) -> list[dict[str, str]]:
    """Load the non-empty files declared by the task's download configuration."""
    instance_dir = root / "file" / task["id"]
    local_files = {path.name.casefold(): path for path in instance_dir.iterdir() if path.is_file()}
    downloads = (
        file_config
        for action in task["config"]
        if action["type"] == "download"
        for file_config in action["parameters"]["files"]
    )

    seed_files = []
    for file_config in downloads:
        name = PurePosixPath(file_config["path"]).name
        name = target_name if name.casefold() == target_name.casefold() else name
        source_path = local_files.get(name.casefold())
        content = source_path.read_bytes() if source_path else b""
        if content:
            seed_files.append(
                {
                    "name": name,
                    "content_b64": base64.b64encode(content).decode("ascii"),
                }
            )
    return seed_files


def build_rows(generation_root: str | Path) -> list[dict]:
    """Build provider-independent Uni-Agent rows from one generation directory."""
    root = Path(generation_root).expanduser().resolve()
    return [build_row(root, task_path) for task_path in sorted((root / "generated_tasks").glob("*.json"))]


def build_row(generation_root: str | Path, task_path: str | Path) -> dict:
    """The Uni-Agent row for one generated task (``<generation_root>/generated_tasks/<id>.json``)."""
    root = Path(generation_root).expanduser().resolve()
    task = json.loads(Path(task_path).read_text(encoding="utf-8"))
    instance_id = task["id"]
    instruction = task["instruction"]
    options = task["evaluator"]["options"]
    app = options["app"]
    officerl_rules_task = _canonical_rule_ids(options["officerl_rules_task"])
    target_name = officerl_rules_task["target_files"][app]["name"]

    seed_files = _build_seed_files(root, task, target_name)
    metadata = {
        "instance_id": instance_id,
        "app": app,
        "target_name": target_name,
        "seed_files": seed_files,
        "officerl_rules_task_json": json.dumps(
            officerl_rules_task, ensure_ascii=False, sort_keys=True, separators=(",", ":")
        ),
    }

    uploaded_files = "\n".join(f"/workspace/{seed_file['name']}" for seed_file in seed_files) or "(none)"

    # No system message. It is not task data -- it is how the policy is asked -- and baking it
    # here froze it at the revision that built the pool. The Task prepends its own.
    prompt = [
        {
            "role": "user",
            "content": USER_PROMPT.format(
                uploaded_files=uploaded_files,
                target_name=target_name,
                instruction=instruction.strip(),
            ),
        },
    ]
    task_config = {
        "name": "office_rl",
        "prompt": prompt,
        "metadata": metadata,
    }
    return {
        "data_source": "office_rl",
        "prompt": prompt,
        "extra_info": {"tools_kwargs": {"task": task_config}},
    }


def main() -> None:
    from datasets import Dataset

    parser = argparse.ArgumentParser(description="Build a Uni-Agent OfficeRL Parquet dataset.")
    parser.add_argument(
        "--generation-root",
        required=True,
        help="a taskgen run directory under .runtime/taskgen",
    )
    parser.add_argument(
        "--output",
        help="output Parquet file; defaults to <generation-root-name>.parquet beside the input directory",
    )
    args = parser.parse_args()

    root = Path(args.generation_root).expanduser().resolve()
    dataset = Dataset.from_list(build_rows(root))
    output = Path(args.output).expanduser() if args.output else root.with_name(f"{root.name}.parquet")
    output.parent.mkdir(parents=True, exist_ok=True)
    dataset.to_parquet(str(output))
    print(f"Wrote {len(dataset)} OfficeRL tasks to {output}", flush=True)


if __name__ == "__main__":
    main()
