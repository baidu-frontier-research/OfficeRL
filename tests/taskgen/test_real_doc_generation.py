"""Generating a task on a real document: the document and its measures, the rules it is asked, the check that the initial document
is still the document, and the prompts and checklist that differ from a generated file's."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path

import pytest

docx = pytest.importorskip("docx")
pptx = pytest.importorskip("pptx")

from taskgen.core.rule_contracts.catalog import load_rule_contract_catalog  # noqa: E402
from taskgen.core.rule_contracts.models import rule_contract_prompt_view  # noqa: E402
from taskgen.core.rule_contracts.scorer_source import rule_implementation_source_bundle  # noqa: E402
from taskgen.core.workflow import prompts  # noqa: E402
from taskgen.core.workflow.auditor import initial_review_checks  # noqa: E402
from taskgen.core.workflow.build_checks import read_plan_file  # noqa: E402
from taskgen.core.workflow.plan import OfficeGenerationPlan  # noqa: E402
from taskgen.real_doc import prompts as real_prompts  # noqa: E402
from taskgen.real_doc.doc_requirements import doc_group_weights, load_doc_requirements  # noqa: E402
from taskgen.real_doc.original_preservation import preservation_findings  # noqa: E402
from taskgen.real_doc.pool_generate import REAL_DOC_REQUIREMENTS_FILE, wants_more  # noqa: E402
from taskgen.real_doc.real_doc import DOC_PROFILE_FILE_NAME, load_real_docs, prepare_real_doc  # noqa: E402


def _report(path: Path, footer: str | None = None) -> Path:
    document = docx.Document()
    document.add_heading("Quarterly Operations Review", level=1)
    for number in range(12):
        document.add_paragraph(
            f"Section {number}: throughput rose in the northern depots while returns fell by a third."
        )
    table = document.add_table(rows=3, cols=3)
    table.cell(0, 0).text = "Depot"
    if footer is not None:
        document.sections[0].footer.paragraphs[0].text = footer
    document.save(path)
    return path


def _doc_dir(root: Path, app: str = "Word", template_id: str = "cc-000000000001") -> Path:
    directory = root / app / template_id
    directory.mkdir(parents=True)
    _report(directory / "Operations Review.docx")
    (directory / "source.json").write_text(
        json.dumps(
            {"file_name": "Operations Review.docx", "sha1": "abc", "original": {"url": "https://example.org/r.docx"}}
        )
    )
    (directory / "profile.json").write_text(
        json.dumps(
            {
                "language": "en",
                "pages": 2,
                "objects": {"tables": 1, "inline_images": 1, "floating_objects": 2},
                "inspection": {"paragraph_count": 13},
            }
        )
    )
    return directory


def _rewrite(path: Path, target: Path, replace: dict[str, bytes] | None = None, drop: tuple[str, ...] = ()) -> Path:
    source = zipfile.ZipFile(path)
    replacements = replace or {}
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as output:
        for info in source.infolist():
            if info.filename not in drop:
                output.writestr(info, replacements.get(info.filename, source.read(info.filename)))
    return target


# --- the document


def test_a_doc_is_loaded_with_its_measures_and_staged_with_its_profile(tmp_path):
    _doc_dir(tmp_path / "docs")
    (tmp_path / "docs" / "Word" / "cc-incomplete").mkdir()  # no profile: not a document
    [doc] = load_real_docs("Word", tmp_path / "docs")
    assert doc.file_name == "Operations Review.docx" and doc.template_id == "cc-000000000001"
    assert doc.measures()["drawings"] == 3 and doc.measures()["tables"] == 1 and doc.measures()["cells"] == 0
    assert doc.measures()["records"] == 0  # a profile without records, as a document's and an older document's are
    assert doc.manifest()["template_id"] == "Word/cc-000000000001"

    copy = prepare_real_doc(doc, tmp_path / "initial")
    assert copy.read_bytes() == doc.path.read_bytes()
    assert json.loads((tmp_path / "initial" / DOC_PROFILE_FILE_NAME).read_text())["objects"]["tables"] == 1


# --- the rules a document is asked


def test_the_repositorys_doc_requirements_name_real_groups():
    requirements = load_doc_requirements(REAL_DOC_REQUIREMENTS_FILE, load_rule_contract_catalog())
    assert requirements["ppt/table_format"].needs == {"tables": 1}
    # every answer_* contract asks at least 50 records of the source data
    assert all(
        requirement.needs == {"records": 50}
        for group, requirement in requirements.items()
        if group.startswith("excel/answer_")
    )


def test_a_group_whose_objects_the_doc_lacks_is_scaled_by_its_factor(tmp_path):
    requirements = load_doc_requirements(REAL_DOC_REQUIREMENTS_FILE, load_rule_contract_catalog())
    weights = {"word/table_format": 2.0, "word/table_cells": 1.0}
    without_tables = doc_group_weights(weights, requirements, {"tables": 0, "drawings": 1})
    assert without_tables["word/table_format"] == 0 and without_tables["word/table_cells"] == pytest.approx(0.3)
    assert without_tables["word/chart_data"] == 0  # unlisted in the weights, so 1, times its factor
    with_tables = doc_group_weights(weights, requirements, {"tables": 2, "drawings": 1, "charts": 1})
    assert with_tables["word/table_format"] == 2.0 and "word/chart_data" not in with_tables


@pytest.mark.parametrize(
    "entry, message",
    [
        ({"needs": {"tables": 0}, "otherwise": 0}, "positive integer"),
        ({"needs": {"tables": 1}, "otherwise": 1.5}, r"\[0, 1\]"),
        ({"needs": {"tables": 1}}, "exactly"),
    ],
)
def test_a_malformed_requirement_fails_the_run(tmp_path, entry, message):
    path = tmp_path / "requirements.yaml"
    path.write_text(json.dumps({"word": {"table_format": entry}}))
    with pytest.raises(ValueError, match=message):
        load_doc_requirements(path, load_rule_contract_catalog())


def test_a_bucket_whose_docs_ran_out_takes_no_more_tasks():
    bucket = {"kept": 1, "failed": 0, "in_flight": 2, "target": 10}
    assert wants_more(bucket)
    assert not wants_more({**bucket, "exhausted": True})


# --- the initial document is still the document


def test_the_doc_itself_and_a_library_round_trip_of_it_are_still_the_doc(tmp_path):
    doc = _report(tmp_path / "doc.docx", footer="Prepared by the operations team")
    assert preservation_findings(doc, doc, "Word") == []
    resaved = tmp_path / "resaved.docx"
    docx.Document(doc).save(resaved)
    assert preservation_findings(doc, resaved, "Word") == []

    deck = pptx.Presentation()
    for title in ("Roadmap", "Risks", "Budget"):
        deck.slides.add_slide(deck.slide_layouts[1]).shapes.title.text = title
    deck.save(tmp_path / "deck.pptx")
    pptx.Presentation(tmp_path / "deck.pptx").save(tmp_path / "deck_resaved.pptx")
    assert preservation_findings(tmp_path / "deck.pptx", tmp_path / "deck_resaved.pptx", "PPT") == []


def test_a_rebuilt_document_is_not_the_doc(tmp_path):
    doc = _report(tmp_path / "doc.docx")
    rebuilt = docx.Document()
    rebuilt.add_paragraph("Quarterly Operations Review")
    rebuilt.add_paragraph("Throughput is summarized in the table below.")
    rebuilt.save(tmp_path / "rebuilt.docx")
    [finding] = preservation_findings(doc, tmp_path / "rebuilt.docx", "Word")
    assert "content structure" in finding["problem"]


def test_a_missing_part_and_a_changed_style_are_findings(tmp_path):
    doc = _report(tmp_path / "doc.docx", footer="Prepared by the operations team")
    footer = next(name for name in zipfile.ZipFile(doc).namelist() if name.startswith("word/footer"))
    styles = zipfile.ZipFile(doc).read("word/styles.xml").replace(b'w:val="Heading1"', b'w:val="Heading9"', 1)
    edited = _rewrite(doc, tmp_path / "edited.docx", replace={"word/styles.xml": styles}, drop=(footer,))
    problems = " | ".join(finding["problem"] for finding in preservation_findings(doc, edited, "Word"))
    assert "missing 1 part" in problems and "carry the original's design" in problems


# --- the plan, the prompts and the checklist


def test_a_plan_on_a_real_doc_must_keep_the_docs_own_file_name(tmp_path):
    plan = {
        "content_plan": {
            "file_name": "Renamed.docx",
            "title": "T",
            "purpose": "P",
            "content_outline": ["a", "b"],
            "required_elements": ["a", "b"],
        },
        "goals": [
            {
                "goal_id": "goal-1",
                "goal": "g",
                "rationale": "r",
                "initial_state": "b",
                "desired_state": ["d"],
                "scoring_rule_name": "word_text_font_size",
            }
        ],
    }
    (tmp_path / "generation_plan.json").write_text(json.dumps(plan))
    with pytest.raises(ValueError, match="real file's own name"):
        read_plan_file(
            tmp_path / "generation_plan.json", "Word", ("word_text_font_size",), file_name="Operations Review.docx"
        )
    read_plan_file(tmp_path / "generation_plan.json", "Word", ("word_text_font_size",))


def _rules():
    catalog = load_rule_contract_catalog()
    return [catalog.get("Word", "word_text_font_size")]


def test_the_plan_prompt_on_a_real_doc_pins_its_file_and_shows_its_pages_and_profile():
    rules = _rules()
    prompt = real_prompts.real_doc_planning_prompt(
        app="Word",
        file_name="Operations Review.docx",
        selected_rule_specs=[rule_contract_prompt_view(rule) for rule in rules],
        scorer_sources=rule_implementation_source_bundle(rules),
        original_pages=["original_pages/page-001.png"],
        profile_file=DOC_PROFILE_FILE_NAME,
    )
    assert (
        '"const": "Operations Review.docx"' in prompt
        and "original_pages/page-001.png" in prompt
        and DOC_PROFILE_FILE_NAME in prompt
    )
    assert "persona" not in prompt and "style-reference" not in prompt
    assert "A choice is a value nothing in the file records" in prompt  # the goal requirements both PLAN prompts share


def test_the_initial_and_gold_prompts_on_a_real_doc_forbid_rewriting_the_file(tmp_path):
    plan = OfficeGenerationPlan.model_validate_json(
        json.dumps(
            {
                "content_plan": {
                    "app": "Excel",
                    "file_format": "xlsx",
                    "file_name": "Budget.xlsx",
                    "title": "T",
                    "purpose": "P",
                    "content_outline": ["a", "b"],
                    "required_elements": ["a", "b"],
                },
                "goals": [
                    {"goal_id": "goal-1", "goal": "g", "rationale": "r", "initial_state": "b", "desired_state": ["d"]}
                ],
            }
        )
    )
    (tmp_path / "initial").mkdir()
    initial = real_prompts.real_doc_initial_prompt(
        plan=plan,
        workspace=tmp_path / "initial",
        office_seed_index={"seeds": []},
        original_copy="original/Budget.xlsx",
        repair_packet=None,
    )
    assert "original/Budget.xlsx" in initial and "openpyxl's save" in initial and "Never rebuild" in initial
    assert "main file-construction library" not in initial and "style reference" not in initial

    (tmp_path / "gold").mkdir()
    kwargs = dict(
        initial_file=tmp_path / "initial" / "Budget.xlsx",
        app="Excel",
        workspace=tmp_path / "gold",
        repair_packet=None,
        prior_libreoffice_resave=False,
        libreoffice_resave_enabled=True,
        office_seed_index={"seeds": []},
    )
    assert "openpyxl's save" in prompts.gold_prompt(**kwargs, real_doc=True)
    assert "Use openpyxl to edit `Budget.xlsx` in place." in prompts.gold_prompt(**kwargs)


def test_the_initial_checklist_on_a_real_doc_holds_it_to_the_original():
    context = {"generation_plan": {"goals": [{"goal_id": "goal-1"}]}, "web_images_enabled": False}
    generated = [check["check_id"] for check in initial_review_checks(context)]
    real = [check["check_id"] for check in initial_review_checks({**context, "real_doc": True})]
    assert "artifact:style-fidelity" in generated and "task:content-plan-fidelity" in generated
    assert real == [
        {
            "artifact:style-fidelity": "artifact:original-fidelity",
            "task:content-plan-fidelity": "task:plan-describes-file",
        }.get(check_id, check_id)
        for check_id in generated
    ]


def test_the_auditor_on_a_real_doc_spares_the_originals_own_defects():
    common = dict(
        rendered_pages=["render/page-001.png"],
        reference_pages=["original_pages/001.png"],
        review_context_file="c.json",
        render_command="r",
        preview_command="p",
    )
    _, gold = prompts.auditor_prompt(scope="gold", real_doc=True, **common)
    assert "block only what the edit introduced" in gold and "original_pages/001.png" in gold
    _, generated_gold = prompts.auditor_prompt(scope="gold", **common)
    assert "original_pages/001.png" not in generated_gold
    _, initial = prompts.auditor_prompt(scope="initial", real_doc=True, **common)
    assert "Pages of the original file as supplied" in initial
    context = {"generation_plan": {"goals": [{"goal_id": "goal-1"}]}, "web_images_enabled": False, "real_doc": True}
    visual = next(check for check in initial_review_checks(context) if check["check_id"] == "artifact:visual-quality")
    assert "never block it" in visual["requirement"]


# --- a conversation the backend could not start, and the original the Auditor compares against


class _Flaky:
    def __init__(self, failures):
        self.failures, self.calls = list(failures), 0

    def __call__(self):
        self.calls += 1
        if self.failures:
            raise RuntimeError(self.failures.pop(0))
        return "thread"


_UNCREATED = (
    "JSON-RPC error -32603: error creating thread: failed to load AGENTS.md instructions: fs sandbox helper failed"
)


def test_a_start_the_server_says_created_no_thread_is_retried_and_any_other_failure_is_not():
    import logging

    from taskgen.core.agents.base import ConversationStartError
    from taskgen.core.agents.codex import thread_lifecycle_with_retries

    logger, slept = logging.getLogger("test"), []
    flaky = _Flaky([_UNCREATED, _UNCREATED])
    assert (
        thread_lifecycle_with_retries(flaky, operation="start", logger=logger, sleep=slept.append, delays=(1, 1, 1))
        == "thread"
    )
    assert flaky.calls == 3 and len(slept) == 2

    with pytest.raises(ConversationStartError, match="error creating thread"):  # retries run out
        thread_lifecycle_with_retries(
            _Flaky([_UNCREATED] * 3), operation="start", logger=logger, sleep=slept.append, delays=(1, 1)
        )
    timed_out = _Flaky(["read timed out"])  # the server may have made a thread whose id never came back
    with pytest.raises(ConversationStartError):
        thread_lifecycle_with_retries(timed_out, operation="start", logger=logger, sleep=slept.append, delays=(1,))
    assert timed_out.calls == 1
    resumed = _Flaky([_UNCREATED])
    with pytest.raises(RuntimeError, match="resume failed") as raised:
        thread_lifecycle_with_retries(resumed, operation="resume", logger=logger, sleep=slept.append, delays=(1,))
    assert resumed.calls == 1 and not isinstance(raised.value, ConversationStartError)
    closing = _Flaky([_UNCREATED])
    with pytest.raises(ConversationStartError):
        thread_lifecycle_with_retries(
            closing, operation="start", logger=logger, closed=lambda: True, sleep=slept.append, delays=(1,)
        )
    assert closing.calls == 1


@pytest.mark.parametrize(
    "error, planned, status", [("start", False, "unstarted"), ("start", True, "failed"), ("other", False, "failed")]
)
def test_a_task_whose_first_conversation_never_started_is_unstarted(tmp_path, monkeypatch, error, planned, status):
    from types import SimpleNamespace

    from taskgen.core.agents.base import ConversationStartError
    from taskgen.real_doc import pool_generate

    selection = SimpleNamespace(task_id="t-1", app="Word", selected_rule_names=("word_text_font",))
    doc = SimpleNamespace(template_id="cc-000000000001")

    def generate(backend, selection, index, run_dir, logger, doc):
        if planned:
            (run_dir / "audit" / selection.task_id).mkdir(parents=True)
            (run_dir / "audit" / selection.task_id / "plan.json").write_text("{}")
        raise ConversationStartError("no thread") if error == "start" else ValueError("bad plan")

    monkeypatch.setattr(pool_generate, "generate_task", generate)
    assert pool_generate.run_task(None, selection, 1, tmp_path, doc) == status


def test_python_tells_the_auditor_whether_the_initial_document_is_the_original(tmp_path):
    from taskgen.real_doc.original_preservation import original_comparison

    doc = _report(tmp_path / "doc.docx")
    assert original_comparison(doc, doc) == {
        "byte_identical": True,
        "added_parts": [],
        "removed_parts": [],
        "changed_parts": [],
    }
    styles = zipfile.ZipFile(doc).read("word/styles.xml").replace(b'w:val="Heading1"', b'w:val="Heading9"', 1)
    edited = _rewrite(doc, tmp_path / "edited.docx", replace={"word/styles.xml": styles})
    comparison = original_comparison(doc, edited)
    assert not comparison["byte_identical"] and comparison["changed_parts"] == ["word/styles.xml"]


def test_on_a_real_doc_the_target_clarity_check_asks_where_an_answer_goes():
    context = {"generation_plan": {"goals": [{"goal_id": "goal-1"}]}, "web_images_enabled": False}
    check = lambda checks: next(
        c["requirement"] for c in checks if c["check_id"] == "goal:goal-1:instruction-target-clarity"
    )
    assert "unused area below" in check(initial_review_checks({**context, "real_doc": True}))
    assert "unused area below" not in check(initial_review_checks(context))
