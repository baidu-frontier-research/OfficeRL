"""Prompt construction for the real-doc route's PLAN and BUILD_INITIAL phases."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Mapping, Sequence

from taskgen.core.preview.commands import generator_preview_prompt_block, managed_preview_commands
from taskgen.core.workflow.plan import PLAN_FILE_NAME, OfficeGenerationPlan, plan_file_schema
from taskgen.core.workflow.prompts import (
    _CONSTRUCTION_LIBRARY,
    _GOAL_REQUIREMENTS,
    _REAL_FILE_EDIT_POLICY,
    LANGUAGE,
    _binding_requirement,
    _libreoffice_generator_file_policy,
    _office_seed_policy,
    _plan_boundary,
    _selected_rule_prompt,
)
from taskgen.core.workflow.task_spec import INITIAL_RESULT_FILE_NAME, initial_result_schema


def real_doc_planning_prompt(
    *,
    app: str,
    file_name: str,
    selected_rule_specs: Sequence[Mapping[str, Any]],
    scorer_sources: Mapping[str, Any],
    original_pages: Sequence[str],
    profile_file: str,
) -> str:
    """PLAN on a real document: edits asked of a document as its author saved it, instead of a file designed for a persona."""
    task_goals = len(selected_rule_specs)
    selected_rule_prompt = _selected_rule_prompt(selected_rule_specs, scorer_sources)
    goal_count = "one task goal" if task_goals == 1 else f"{task_goals} task goals"
    goal_ids = (
        "Use the single id `goal-1`."
        if task_goals == 1
        else f"Use contiguous ids `goal-1` through `goal-{task_goals}`."
    )
    plan_schema = plan_file_schema(app, tuple(spec["rule_name"] for spec in selected_rule_specs), file_name=file_name)
    pages_prompt, schema_prompt = (
        json.dumps(list(original_pages), ensure_ascii=False, indent=2),
        json.dumps(plan_schema, ensure_ascii=False, indent=2),
    )

    return f"""
Phase: PLAN
Active workspace: `.`
Plan JSON target: `{PLAN_FILE_NAME}`

Plan edits to one real {app} file, `{file_name}` in the active workspace: a document someone made and
saved in Office. It is the task's initial document as it stands. Its owner will ask for the edits you
plan, and a policy will make them.

Office app: {app}
Instruction language: {LANGUAGE}

Python-selected {app} rule-specification and effective-evaluator-source pairs:
{selected_rule_prompt}

The file's pages as LibreOffice renders them, relative to the active workspace:
{pages_prompt}

`{profile_file}` lists what the file holds: an inventory of its objects, and a library's reading of its
text, tables, slides or sheets. Read it, open with Read the pages that hold the objects you plan on
(you need not open every page of a long file), and inspect `{file_name}` with
{_CONSTRUCTION_LIBRARY[app]} wherever you need more. During PLAN, modify none of them.

Write a content brief that describes the file as it is, plus {goal_count}. In `content_plan`,
`file_name` is `{file_name}`; `title`, `purpose` and `content_outline` say what the document is, what it
is for and how it is laid out; `required_elements` names the objects of the file the goals act on, as
they appear in it. Write each goal as a scored change the assigned rule can evaluate. Write the result
as UTF-8 JSON to the exact plan target above and validate it against this schema:
{schema_prompt}

{goal_ids} During PLAN, create no other files. After writing the plan, return only the
acknowledgement required by the response schema; do not repeat the plan in your response.

Planning requirements:
- Every goal acts on the file as it is. Its target is an object the file already holds -- a
  paragraph, a table, a slide, a shape, a chart, a cell range -- named the way its owner would name
  it, and its rule fails on the file as supplied. Prefer goals that need no change to the
  file before the policy starts, and never plan one that needs the file rebuilt, restyled or
  reorganized first.
- A goal that asks for a new object puts it in a place the file already has, and its goal says to
  create it.
- Plan edits the file's owner would plausibly want for this document, in the document's own terms. A
  goal may quote the file's own text to locate its target, in the file's language.
- A goal that writes values into cells -- a computed result, a filled column, a new list or
  table -- says exactly where they go, since its rule reads them from those cells only and a policy
  that writes the right values one row or column away is scored 0. Where the file already labels the
  cells (a heading over an empty column, a field label beside a blank cell), the goal may quote the
  label; anywhere else -- a new column, a block in an unused area -- the goal names the cells as a
  user would type them ("in U69:U73", "in column D, rows 2 through 52").
- Every goal must be deterministic and compatible with any other goal.
{_GOAL_REQUIREMENTS}
""".strip()


def real_doc_initial_prompt(
    *,
    plan: OfficeGenerationPlan,
    workspace: Path,
    office_seed_index: Mapping[str, Any],
    original_copy: str,
    repair_packet: Mapping[str, Any] | None,
) -> str:
    """BUILD_INITIAL on a real document: the file stays as supplied unless an initial state needs one edit, and the Generator
    binds every goal to the target the file already holds."""
    plan_file, initial_result_file, content_plan = PLAN_FILE_NAME, INITIAL_RESULT_FILE_NAME, plan.content_plan
    office_file = workspace / content_plan.file_name
    preview_policy = generator_preview_prompt_block(
        *managed_preview_commands(workspace=workspace, office_file=office_file, review_id="initial"),
        review_goal="The initial document must be the supplied document, unchanged except for "
        "an edit a goal's initial state requires, with every target "
        "where its anchor says.",
    )
    file_state_policy = _libreoffice_generator_file_policy(
        office_file, prior_libreoffice_resave=False, libreoffice_resave_enabled=False
    )
    office_seed_policy = _office_seed_policy(office_seed_index)

    if repair_packet is not None:
        turn_policy = f"""
Mode: repair

Continue from the same Generator conversation. Reopen `{content_plan.file_name}`, `{plan_file}`, and
`{initial_result_file}` from disk. Repair every blocking finding below. Change `{plan_file}`,
`{initial_result_file}` and, only where a finding requires it, the Office file. `{original_copy}` is
the file as supplied; restore from it rather than repair a damaged copy.

Python-generated repair packet:
```json
{json.dumps(repair_packet, ensure_ascii=False, indent=2)}
```
""".strip()
    else:
        turn_policy = f"""
Mode: initial build

Continue from the same Generator conversation. Python has validated and accepted the plan currently
stored at `{plan_file}`. Reopen `{plan_file}` and `{content_plan.file_name}` from disk and treat them as
authoritative.

`{content_plan.file_name}` is the initial document: the real document as supplied, which the task starts from.

Write complete initial-document metadata as UTF-8 JSON to `{initial_result_file}` using this schema:
{json.dumps(initial_result_schema(len(plan.goals)), ensure_ascii=False, indent=2)}
""".strip()

    return f"""
Phase: BUILD_INITIAL
Active workspace: `.`

{turn_policy}

{file_state_policy}

{office_seed_policy}

{_plan_boundary(plan_file, initial_result_file)}

Initial-document requirements:
- `{content_plan.file_name}` is a real document as its author saved it, and the task's initial document as it
  stands. Never rebuild, recreate, restyle or reorganize it, and never save it through a library that
  rewrites the whole package.
- Leave it unchanged when every goal's target is already in the state its `initial_state`
  describes, which is the usual case. Otherwise make the smallest edit that puts that target into
  that state and nothing else, and never touch the theme, styles, numbering, masters or layouts.
{_REAL_FILE_EDIT_POLICY}
- Python compares the initial document with the file as supplied, `{original_copy}`: a part gone, a theme,
  style, master or layout changed, or most of the content structure or text lost fails the attempt.
- For every goal, bind the assigned rule to the real, stable, naturally identifiable target the
  plan names, with specification-valid parameters, so that it evaluates false on the initial document.
  Do not add evaluator-only text, decoys, or technical anchors, and never expose rule names in visible
  content.
{_binding_requirement(initial_result_file)}
- A goal whose rule reads cells by address names those cells, or quotes the label the file puts
  over them. Python checks this against the addresses you bind; revise the goal where it does not.
- Inspect the saved package before you write `{initial_result_file}`, and keep it consistent with
  the structure actually present.
- Do not create a task instruction, gold document, scorer configuration, or answer file yet.

{preview_policy}

Keep every field of `{initial_result_file}` consistent with the final artifact, including the
checks actually run and all known limitations. After completing both JSON files, and any edit the
Office file needed, return only the requested file acknowledgement; do not repeat their contents.
""".strip()
