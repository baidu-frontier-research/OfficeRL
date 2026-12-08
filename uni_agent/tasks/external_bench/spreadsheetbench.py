# ruff: noqa: E501
"""SpreadsheetBench Verified as an ``external_bench`` pool.

Verified, not the 912 set: every Verified task has exactly one test case. On the 912 set the
official protocol shows the model the first case only and re-runs the code it wrote on the other
two, which has no equivalent for an agent that edits files instead of emitting one script.

The user message gives the same five fields as the official multi-round prompt
(``inference/prompt_format.py:PROMPT_NO_DF_RCT_FORMAT``) with the same descriptions, and leaves out
what is specific to that harness: the Python-only interaction and its round count. No data preview,
matching that prompt; the agent reads the workbook itself.

All 400 tasks are built, the two flagged ``exclude`` included: which ones count is the scorer's
decision, and it reports both.
"""

from __future__ import annotations

import json
from pathlib import Path

from .pool import make_row

BENCHMARK = "spreadsheetbench"

USER_PROMPT = """
You need to solve the spreadsheet manipulation question below. It carries five pieces of information:
- instruction: The question about spreadsheet manipulation.
- spreadsheet_path: The path of the spreadsheet file you need to manipulate.
- instruction_type: There are two values (Cell-Level Manipulation, Sheet-Level Manipulation) used to indicate whether the answer to this question applies only to specific cells or to the entire worksheet.
- answer_position: The position need to be modified or filled. For Cell-Level Manipulation questions, this field is filled with the cell position; for Sheet-Level Manipulation, it is the maximum range of cells you need to modify. You only need to modify or fill in values within the cell range specified by answer_position.
- output_path: You need to generate the modified spreadsheet file in this new path.

### instruction
{instruction}

### spreadsheet_path
{spreadsheet_path}

### instruction_type
{instruction_type}

### answer_position
{answer_position}

### output_path
{output_path}

Leave the file at spreadsheet_path as it is. The finished workbook must be at output_path before you finish.
""".strip()


def input_path(task_dir: Path, instance_id: str) -> Path:
    """The task's initial workbook. Five Verified tasks name it ``initial.xlsx`` instead."""
    numbered = task_dir / f"1_{instance_id}_init.xlsx"
    return numbered if numbered.is_file() else task_dir / "initial.xlsx"


def sandbox_paths(instance_id: str) -> tuple[str, str]:
    """Where the episode's input goes and where its output is read back from."""
    return f"/workspace/1_{instance_id}_init.xlsx", f"/workspace/output/1_{instance_id}_output.xlsx"


def build_rows(dataset_root: str | Path) -> list[dict]:
    """One row per task in ``<dataset_root>/dataset.json``, in the dataset's own order."""
    root = Path(dataset_root)
    rows = []
    for item in json.loads((root / "dataset.json").read_text(encoding="utf-8")):
        instance_id = str(item["id"])
        source = input_path(root / item["spreadsheet_path"], instance_id)
        seed, output = sandbox_paths(instance_id)
        rows.append(
            make_row(
                benchmark=BENCHMARK,
                instance_id=instance_id,
                user_message=USER_PROMPT.format(
                    instruction=item["instruction"],
                    spreadsheet_path=seed,
                    instruction_type=item["instruction_type"],
                    answer_position=item["answer_position"],
                    output_path=output,
                ),
                seed_files={seed: source.read_bytes()},
                collect=[output],
                instruction_type=item["instruction_type"],
            )
        )
    return rows
