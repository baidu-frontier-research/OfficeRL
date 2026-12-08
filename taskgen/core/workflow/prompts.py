"""Pure prompt construction for workflow stages, shared by both generation routes.

The route-specific builders live beside each route's generate_task: taskgen/synth_doc/prompts.py
(planning_prompt, initial_prompt) and taskgen/real_doc/prompts.py (real_doc_planning_prompt,
real_doc_initial_prompt).
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Mapping, Sequence

from ..preview.commands import generator_preview_prompt_block, managed_preview_commands
from .task_spec import FINAL_TASK_SPEC_FILE_NAME

_CONSTRUCTION_LIBRARY = {"Excel": "openpyxl", "Word": "python-docx", "PPT": "python-pptx"}
IMAGE_ASSETS_DIR_NAME = "image_assets"
LANGUAGE = "en"  # of the visible Office content


#: How every goal is written and bound, on a generated file or a real one: the end of both PLAN prompts.
_GOAL_REQUIREMENTS = """
- Assign each selected `rule_name` exactly once through `scoring_rule_name`. Use only the selected
  rule specifications above. Read the paired scorer source to confirm parameters and to infer a
  tighter selector or extra invariant the implementation actually checks.
- Write one scored change per goal, preferably one `desired_state` item: the target the
  parameters can select and the one value the rule can check. Do not add extras the rule
  cannot evaluate, such as keeping other text, order, connectors, layout, or style unchanged.
- `goal` must name the visible Office object that `desired_state` applies to. If the object
  does not exist in the initial document, say to create it. Do not turn that creation step into
  an extra scored claim.
- The policy reads the instruction and never the parameters, so `goal` must determine every value
  its rule is scored against -- and a value is determined in one of two ways.
  A choice is a value nothing in the file records, and `goal` must state it. A colour or a
  magnitude is a choice, so write it out the way a user would: "#2F75B5" or "RGB(47, 117, 181)",
  "36 characters wide", "1.2 seconds", "1.5 lines". A colour word alone does not pick one hex out
  of the many oranges and is rejected. Where the choice is a name for a concept rather than a
  number -- a label position, a numbering style, a 3-D preset -- name the concept in user
  language ("outside the end of each bar", "numbered 1., 2., 3.") and never the format token
  itself.
  A result is a value the initial document already fixes: a total, a count, an average, a looked-up
  entry, a derived text or date, a range or a reference. `goal` asks for it the way the file's
  owner would -- which data, which records, what the result is for -- and settles every
  convention the data leaves open, such as whether an end date counts, how ties are broken or what
  an unmatched key gets. It must not state the result, because the policy producing it is the
  task; a goal that writes out a result it was meant to ask for has become data entry. Nor does it
  prescribe the method -- the steps, the key columns to match, the function to use -- when the
  data already settles them, since working that out is part of the task too.
  `desired_state` records the result either way, since only the goal reaches the policy.
- Keep all goals inside the single planned Office file.
- Except for `scoring_rule_name`, do not expose evaluator, rule specification, scorer, OOXML,
  internal identifier, or reference-image implementation details in plan fields or visible Office
  content.""".strip()


def _selected_rule_prompt(selected_rule_specs: Sequence[Mapping[str, Any]], scorer_sources: Mapping[str, Any]) -> str:
    # Each selected rule's specification beside the scorer source it runs -- its entry point, then
    # its rule-module call graph -- and once, the shared definitions those bottom out in.
    sources_by_rule = {rule["rule_name"]: rule for rule in scorer_sources["rules"]}
    sections = []

    for index, rule_spec in enumerate(selected_rule_specs, start=1):
        rule_name = rule_spec["rule_name"]
        source = sources_by_rule[rule_name]
        scorer_source = "\n".join(
            [
                f"# Effective scorer entry: {source['function']}",
                f"# Source file: {source['source_file']}",
                f"# Adapter: {source['adapter']}",
                "# Bound arguments: " + json.dumps(source["bound_arguments"], ensure_ascii=False),
                "# Shared definitions used: " + (", ".join(source["shared_helpers_used"]) or "none"),
                source["code"],
                "",
                _definitions_prompt(source["rule_dependencies"], "Rule-module"),
            ]
        ).rstrip()
        sections.append(f"""### Selected rule {index}: `{rule_name}`

Rule specification:
```json
{json.dumps(rule_spec, ensure_ascii=False, indent=2)}
```

Python scorer source:
```python
{scorer_source}
```""")

    if scorer_sources["shared_helpers"]:
        sections.append(f"""### Shared scorer definitions

Every rule above bottoms out in these; each rule names the ones it uses under
`# Shared definitions used`.
```python
{_definitions_prompt(scorer_sources["shared_helpers"], "Shared")}
```""")

    return "\n\n".join(sections)


def _definitions_prompt(definitions: Sequence[Mapping[str, Any]], scope: str) -> str:
    """Render scorer functions and the constants they read, each labelled."""
    return "\n\n".join(
        f"# {scope} {'constant' if definition['kind'] == 'constant' else 'dependency'}: "
        f"{definition['name']} ({definition['source_file']})\n{definition['code']}"
        for definition in definitions
    )


def gold_prompt(
    *,
    initial_file: Path,
    app: str,
    workspace: Path,
    repair_packet: Mapping[str, Any] | None,
    prior_libreoffice_resave: bool,
    libreoffice_resave_enabled: bool,
    office_seed_index: Mapping[str, Any],
    real_doc: bool = False,
) -> str:
    feedback = ""
    if repair_packet is not None:
        feedback = f"""

This is an Office-artifact repair turn. The task spec is immutable. Repair only the Office file
and address every blocking finding in the following Python-generated repair packet.

Python-generated repair packet:
```json
{json.dumps(repair_packet, ensure_ascii=False, indent=2)}
```
"""

    office_file = workspace / initial_file.name
    file_state_policy = _libreoffice_generator_file_policy(
        office_file,
        prior_libreoffice_resave=prior_libreoffice_resave,
        libreoffice_resave_enabled=libreoffice_resave_enabled,
    )
    office_seed_policy = _office_seed_policy(office_seed_index)
    preview_policy = generator_preview_prompt_block(
        *managed_preview_commands(workspace=workspace, office_file=office_file, review_id="gold"),
        review_goal="The gold document must implement every final goal visibly and "
        "accurately while unrelated initial-document content remains intact.",
    )
    office_name, construction_library = initial_file.name, _CONSTRUCTION_LIBRARY[app]
    edit_policy = (
        f"`{office_name}` is a real document, so edit it where the goals need it and nowhere else.\n"
        f"{_REAL_FILE_EDIT_POLICY}\n"
        if real_doc
        else f"Use {construction_library} to edit `{office_name}` in place."
    )
    task_spec_file = (
        (initial_file.parent / FINAL_TASK_SPEC_FILE_NAME)
        .resolve()
        .relative_to(workspace.resolve(), walk_up=True)
        .as_posix()
    )

    return f"""
Phase: BUILD_GOLD
Active writable workspace: `.`

Continue from the same Generator conversation. Python accepted the initial document and froze the
task you designed in PLAN and BUILD_INITIAL. Reopen `{office_name}` and `{task_spec_file}` from
disk and treat those files as authoritative.

{file_state_policy}

{office_seed_policy}

Modify the existing copy `{office_name}` in place. Implement every final
goal exactly as planned, editing the package's own markup, and preserve unrelated content.
The rule bindings tell you how success will be observed, but do
not authorize narrowing the user goal or creating hidden or decoy content. Do not change task
wording, goals, rules, parameters, or filename.

{edit_policy} After saving,
inspect the on-disk package before you report checks. Visible content language: {LANGUAGE}.

The rendered preview comes from LibreOffice, which does not draw every effect Office does -- a
reflection, a page border, some page backgrounds. When an effect you wrote correctly does not
show there, leave the markup as it is and say so in known limitations. Never add a shape, a
picture, text, or header or footer content to imitate how the effect should look: a copy of a
shape or a page-sized drawing behind the text scores the gold document 0.

Return only a concise implementation summary, the checks actually run, and known limitations.

{preview_policy}
{feedback}
""".strip()


_INITIAL_REVIEW_INSTRUCTIONS = (
    "Treat this as the complete task-design and initial-document publication gate, and fail closed "
    "when evidence is missing or contradictory. Establish every verdict from the active "
    "workspace, the real Office package, and the rendered pages yourself; the Generator result "
    "is a claim to audit, not evidence. Treat missing, malformed, extra, false, or "
    "evaluator-leaking evidence as an error. A passing deterministic check never demonstrates "
    "instruction alignment, instruction operability, factual before-state accuracy, visual "
    "quality, or semantic coverage, so never cite one for those judgements."
)

#: Scored-claim coverage is audited once, at the initial-document gate, where the plan, the rule
#: source and an editable task spec are all in scope. By this phase the spec is frozen and
#: BUILD_GOLD may only edit the Office file, so a coverage verdict here has nothing it can repair:
#: it just spends every remaining attempt on the same finding. Coverage doubts belong in `notes`,
#: which are recorded for diagnosis without gating.
_GOLD_REVIEW_INSTRUCTIONS = (
    "Check every rendered page for visual defects. Audit the gold-document edit only: every scored "
    "change must be present in the package's own markup, reached without hidden or decoy "
    "content, and made without disturbing unrelated content. LibreOffice does not draw every "
    "effect Office does (a reflection, a page border, some page backgrounds), so an effect "
    "that is correct in the markup but missing from the render is not a defect: never ask for "
    "it to be made visible, and block any shape, picture, text, or header or footer content "
    "the edit added to imitate how the effect should look. Also verify real anchors, no "
    "evaluator leakage, and no contradiction the edit introduced. The task spec is frozen and "
    "only the Office file can be repaired here, so never block on its goals, rules, "
    "parameters, `desired_state`, or `coverage_rationale`, and never re-audit scored-claim "
    "coverage; record any such doubt as a note instead. Explain every finding in concrete "
    "artifact terms."
)


def auditor_prompt(
    *,
    scope: str,
    rendered_pages: Sequence[str],
    reference_pages: Sequence[str],
    review_context_file: str,
    render_command: str,
    preview_command: str,
    real_doc: bool = False,
) -> tuple[str, str]:
    """The Auditor's phase and prompt: the initial gate answers the checklist in the review context, the gold gate audits the edit.

    On a real document the reference pages are the original file's, which the initial document is compared with, not a style to follow.
    """
    if scope == "initial":
        phase, instructions = "AUDIT_INITIAL", _INITIAL_REVIEW_INSTRUCTIONS
        reference_label = (
            "Pages of the original file as supplied, which the initial document must still be"
            if real_doc
            else "Style-reference PNG files"
        )
        reference_block = f"""
{reference_label}, relative to the active workspace:
{json.dumps(reference_pages, ensure_ascii=False, indent=2)}
""".strip()
        checklist = (
            "\nTreat the `review_checks` array in the review-context file as the authoritative "
            "checklist. Return exactly one result per check in the original order, preserving "
            "its `check_id`, with a `pass` or `block` verdict and direct artifact/context "
            "evidence. Each blocked check must have one or more `blocking_findings` with the "
            "same `check_id`; passed checks must have none."
        )
    else:
        phase, instructions, reference_block, checklist = "AUDIT_GOLD", _GOLD_REVIEW_INSTRUCTIONS, "", ""
        if real_doc:
            instructions += (
                " The initial document is a real document as its author saved it, so a defect it already has is not "
                "the edit's: block only what the edit introduced."
            )
            reference_block = f"""
Pages of the original file as supplied, which the initial document was built on, relative to the active workspace:
{json.dumps(reference_pages, ensure_ascii=False, indent=2)}
""".strip()

    prompt = f"""
Phase: {phase}
Review scope: {scope}
Active artifact workspace: `.`

Rendered PNG files, relative to the active workspace:
{json.dumps(rendered_pages, ensure_ascii=False, indent=2)}

{reference_block}

Python-generated review context JSON: `{review_context_file}`
{checklist}

At the start of every Auditor turn, reopen `{review_context_file}`, the supplied Office artifact,
and every listed PNG from disk. Use the current files rather than conversation memory, and do not
modify any supplied evidence.

{instructions}

If a fresh render is needed, run these commands separately, then open every generated `page-*.png`:
`{render_command}`
`{preview_command}`

Use `blocking_findings` only for defects that require repair before publication. Each finding
states the problem and evidence only. Put concrete non-blocking
observations in `notes` and omit stylistic preferences.
""".strip()
    return phase, prompt


#: How a real file may be edited without rewriting it, said in the BUILD_INITIAL and BUILD_GOLD prompts of a task on one.
_REAL_FILE_EDIT_POLICY = """
- Make an edit to a .docx or .pptx through python-docx or python-pptx, which keep the parts they do
  not model, or through the package's own XML. Make an edit to an .xlsx through its package XML
  (zipfile and lxml): openpyxl's save rewrites the whole workbook and drops the drawings, extensions
  and formatting it does not model.
""".strip()


def _plan_boundary(plan_file: str, initial_result_file: str) -> str:
    """What a BUILD_INITIAL turn may and may not revise of the plan, on a generated file or a real one."""
    return f"""
Plan boundary:
- Use paths relative to the active workspace.
- Preserve `content_plan.file_name`, the goal count, goal order and ids, and every
  `scoring_rule_name` in `{plan_file}`.
- A blocking finding is enough reason to revise the remaining content-plan fields and the
  natural `goal`, `rationale`, `initial_state`, and `desired_state`, and to update
  `{initial_result_file}` to match.
- If the assigned rule cannot cover the current goal, narrow `desired_state` to the one
  outcome it can evaluate. Keep `goal` as a natural instruction for that same outcome: name
  the object it applies to, including any required creation step.
  Keep each edited JSON file complete; never write a patch document.""".strip()


def _binding_requirement(initial_result_file: str) -> str:
    """How a BUILD_INITIAL turn writes its anchors and bindings, on a generated file or a real one."""
    return f"""
- In `{initial_result_file}`, write one truthful `goal_anchors` entry and one `goal_bindings`
  entry for every goal. Bind only the current `desired_state` with specification-valid parameters
  and truthful selector/before/after evidence. Do not include `rule_name` in a rule entry; Python
  adds the frozen assigned rule. State in `coverage_rationale` why these parameter sets cover
  the goal: which parameter selects the target and which value the rule compares. Add a
  second rule entry only when the one scored change produces a second fact the same rule can only
  observe through another parameter set, and say why neither entry alone establishes it.""".strip()


def _office_seed_policy(office_seed_index: Mapping[str, Any]) -> str:
    """Tell the Generator the pre-made native objects are there to be transplanted.

    The construction library cannot build SmartArt, a PivotTable or a slicer, so a Generator told to
    produce one invents grouped shapes that look right and fail every structural check. Naming the
    seed files, the object each holds and the rule each serves is what turns "create a process
    diagram" into "move these parts into your package".
    """

    if not office_seed_index["seeds"]:
        return ""
    listing = json.dumps(office_seed_index["seeds"], ensure_ascii=False, indent=2)
    return f"""
Pre-made native objects, relative to the active workspace:
```json
{listing}
```

Each listed file is a Microsoft Office file holding one native object your construction library
cannot create from nothing. For every scored rule a seed serves, take the object from the seed
instead of building a lookalike: copy the object's package parts and the relationships that
reach them into the file you are producing, keep the part names and ids consistent, and then
give the object your own content. Never present grouped shapes, a picture, or a cell range as
one of these objects. Leave each seed file itself unmodified, and do not ship it as the
deliverable. Objects no listed seed covers are yours to build normally.
""".strip()


def _libreoffice_generator_file_policy(
    office_file: Path, *, prior_libreoffice_resave: bool, libreoffice_resave_enabled: bool
) -> str:
    """Say who owns the artifact's bytes between Generator turns.

    A same-format LibreOffice save rewrites markup LibreOffice does not model, so the Generator
    must never run one either way. Python runs it only for the tasks whose selected rules read
    what that save computes, and the Generator needs to know which of the two it is working under.
    """
    notices = [
        "File state:",
        f"- Never save `{office_file.name}` back through LibreOffice yourself. That same-format round trip drops markup "
        f"LibreOffice does not model.",
    ]

    if not libreoffice_resave_enabled:
        return "\n".join(
            [
                *notices,
                f"- Nothing rewrites `{office_file.name}` after your turn: the bytes you write are the bytes that get "
                f"inspected, rendered, scored, and published.",
            ]
        )
    notices.append(
        f"- Python resaves `{office_file.name}` in place with LibreOffice after every Generator turn and before "
        f"validation, because a selected rule reads what that save computes."
    )
    if prior_libreoffice_resave:
        notices.append(
            f"- The current `{office_file.name}` already contains LibreOffice-saved output from before this turn. "
            f"Reopen it from disk before editing or inspecting"
        )
    return "\n".join(notices)
