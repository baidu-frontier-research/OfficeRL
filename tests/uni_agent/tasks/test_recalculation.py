"""The rules that read computed values are judged on a recalculated copy, and nothing else is."""

from __future__ import annotations

import asyncio
import base64
import io
import json
import tempfile
import zipfile
from pathlib import Path
from types import SimpleNamespace

import openpyxl

import uni_agent.tasks.office_rl.task as task_module
from uni_agent.agents.base import AgentResult
from officerl_rules.osworld_metric import score_office_rules
from uni_agent.tasks.office_rl.recalculation import needs_recalculation, recalculate
from uni_agent.tasks.office_rl.reward import compute_reward
from uni_agent.tasks.office_rl.task import OfficeRLTask, OfficeRLTaskConfig


def _workbook(**cells: object) -> bytes:
    book = openpyxl.Workbook()
    for address, value in cells.items():
        book.active[address] = value
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


# What a policy saving through openpyxl hands in: the formula, and no result for it.
SUBMITTED = _workbook(A1=2, A2=3, B1="=SUM(A1:A2)")
# What LibreOffice makes of it. Given as the value alone, so a rule that read this copy instead of
# the submission would find no formula in it.
RECALCULATED = _workbook(A1=2, A2=3, B1=5)


def _metadata(groups: list[dict], target: str = "book.xlsx", app: str = "Excel") -> dict:
    return {
        "instance_id": "recalc",
        "app": app,
        "target_name": target,
        "seed_files": [{"name": target, "content_b64": base64.b64encode(SUBMITTED).decode("ascii")}],
        "officerl_rules_task_json": json.dumps(
            {"target_files": {app: {"name": target}}, "rules": {app: {"groups": groups}}}
        ),
    }


def _group(index: int, name: str, **params: object) -> dict:
    return {
        "full_score": 1.0,
        "logic": "AND",
        "rules": [{"id": f"goal-{index}/rule:1", "name": name, "params": params, "error_message": name}],
    }


ANSWER = _group(1, "excel_answer_aggregate", addresses="A1:B1", expected_values=[2, 5])
FORMULA = _group(2, "excel_cell_formula_function", addresses="B1", expected_function="SUM")


def _passed(info: dict) -> list[bool]:
    return [group["passed"] for group in info["groups"]]


def test_a_formula_answer_needs_the_recalculated_copy_and_nothing_else_reads_it():
    metadata = _metadata([ANSWER, FORMULA])

    score, info = compute_reward(SUBMITTED, metadata)
    assert _passed(info) == [False, True]
    assert info["recalculated"] is False
    # Scored without the copy its rules need, the submission scores nothing.
    assert score == 0.0 and info["recalculation_missing"] is True

    score, info = compute_reward(SUBMITTED, metadata, RECALCULATED)
    # The formula rule still reads the submission, which is the only one of the two with a formula.
    assert _passed(info) == [True, True]
    assert score == 1.0
    assert info["recalculated"] is True


def test_the_preservation_check_reads_the_submission_not_the_copy():
    # A copy that lost the seed's content must not decide whether the submission kept it.
    _, info = compute_reward(SUBMITTED, _metadata([ANSWER]), _workbook(B1=5))
    assert info["preserved"] is True


def test_only_tasks_scoring_a_computed_value_need_recalculation():
    assert needs_recalculation(_metadata([ANSWER]))
    assert needs_recalculation(_metadata([FORMULA, _group(3, "excel_cell_number", addresses="B1", expected_numbers=["5"], precision=0)]))
    assert not needs_recalculation(_metadata([FORMULA]))
    # A rule reading the submission's own chart but the cells it names from the copy.
    assert needs_recalculation(_metadata([_group(4, "excel_chart_text", expected_texts=["Sales"])]))
    # A computed value only a spreadsheet carries: another format has nothing to recalculate.
    assert not needs_recalculation(_metadata([ANSWER], target="book.docx"))


def test_a_preservation_guard_reading_values_also_needs_it():
    metadata = _metadata([FORMULA])
    task = json.loads(metadata["officerl_rules_task_json"])
    task["preservation_guards"] = {
        "Excel": {"logic": "AND", "failure_policy": "zero_score", "rules": ANSWER["rules"]},
    }
    metadata["officerl_rules_task_json"] = json.dumps(task)
    assert needs_recalculation(metadata)


def _forged() -> bytes:
    """The submission's own cached result, 999, for a formula that computes 5."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(SUBMITTED)) as source, zipfile.ZipFile(out, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b"<f>SUM(A1:A2)</f><v></v>", b"<f>SUM(A1:A2)</f><v>999</v>")
                assert b"<v>999</v>" in data
            target.writestr(name, data)
    return out.getvalue()


FORGED_ANSWER = _group(5, "excel_cell_number", addresses="B1", expected_numbers=["999"], precision=0)


def test_a_version_libreoffice_gave_no_copy_of_cannot_score_on_values_it_wrote_itself():
    # LibreOffice refuses some packages a lenient reader still parses -- one whose
    # [Content_Types].xml was deleted, say -- and the rules would then read the cached <v>.
    metadata = _metadata([FORGED_ANSWER])
    score, info = compute_reward(_forged(), metadata, None)
    assert _passed(info) == [True]
    assert score == 0.0
    assert info["recalculation_missing"] is True and info["recalculated"] is False

    # The copy LibreOffice computes is what decides.
    score, info = compute_reward(_forged(), metadata, RECALCULATED)
    assert score == 0.0 and _passed(info) == [False] and info["recalculation_missing"] is False


def test_a_task_reading_no_computed_value_needs_no_copy():
    score, info = compute_reward(SUBMITTED, _metadata([FORMULA]), None)
    assert score == 1.0 and info["recalculation_missing"] is False


def test_a_caller_scoring_computed_files_reads_their_cached_values():
    # The task generator scores files LibreOffice already saved, and asks for no copy.
    metadata = _metadata([FORGED_ANSWER])
    with tempfile.TemporaryDirectory() as directory:
        path = Path(directory) / "book.xlsx"
        path.write_bytes(_forged())
        options = dict(
            app="Excel",
            bundle_root=directory,
            officerl_rules_task=json.loads(metadata["officerl_rules_task_json"]),
            seed=SUBMITTED,
        )
        assert score_office_rules(path, **options) == 1.0
        assert score_office_rules(path, **options, recalculation_required=True) == 0.0


class FakeSandbox:
    """Enough of a sandbox to run `recalculate`: files, `test -f`, `rm -rf`, and a stand-in soffice."""

    def __init__(self):
        self.files: dict[str, bytes] = {}
        self.conversions: list[list[str]] = []

    async def write_file(self, path, content):
        self.files[path] = content.encode() if isinstance(content, str) else content

    async def read_file(self, path):
        return self.files[path]

    async def exec(self, argv, timeout=None):
        assert argv[:2] == ["test", "-f"]
        return SimpleNamespace(exit_code=0 if argv[2] in self.files else 1, stdout="", stderr="")

    async def exec_shell(self, script, timeout=None):
        if script.startswith("rm -rf "):
            root = script.split()[-1]
            self.files = {path: data for path, data in self.files.items() if not path.startswith(root)}
        elif "soffice" in script:
            inputs = sorted(path for path in self.files if "/in/" in path)
            self.conversions.append(inputs)
            for path in inputs:
                if self.files[path] != b"torn":
                    self.files[path.replace("/in/", "/out/")] = b"recalculated:" + self.files[path]
        return SimpleNamespace(exit_code=0, stdout="", stderr="")


def test_recalculate_converts_each_distinct_version_once_in_one_run():
    sandbox = FakeSandbox()
    copies = asyncio.run(recalculate(sandbox, [b"final", None, b"turn-3", b"final", b"torn"], "book.xlsx"))

    assert copies == [b"recalculated:final", None, b"recalculated:turn-3", b"recalculated:final", None]
    # One LibreOffice run for the lot, and the duplicate converted once.
    assert len(sandbox.conversions) == 1 and len(sandbox.conversions[0]) == 3
    # Nothing is left behind for a later step of the episode to trip over.
    assert sandbox.files == {}


def test_recalculate_writes_a_profile_that_recalculates_every_formula():
    sandbox = FakeSandbox()
    written = {}
    original = sandbox.write_file

    async def spy(path, content):
        written[path] = content
        await original(path, content)

    sandbox.write_file = spy
    asyncio.run(recalculate(sandbox, [b"final"], "book.xlsx"))
    (profile,) = [content for path, content in written.items() if path.endswith("registrymodifications.xcu")]
    assert 'oor:name="OOXMLRecalcMode"' in profile and "<value>0</value>" in profile


def test_recalculate_bounds_libreoffice_threads_to_the_sandbox():
    # Without the bound, Calc's save on a many-core node cannot start its threads under the
    # sandbox's process limit and leaves no file.
    sandbox = FakeSandbox()
    scripts = []
    original = sandbox.exec_shell

    async def spy(script, timeout=None):
        scripts.append(script)
        return await original(script, timeout)

    sandbox.exec_shell = spy
    asyncio.run(recalculate(sandbox, [b"final"], "book.xlsx"))
    (conversion,) = [script for script in scripts if "soffice" in script]
    assert "MAX_CONCURRENCY=" in conversion.split("soffice")[0]


def test_a_format_without_computed_values_is_not_converted():
    sandbox = FakeSandbox()
    assert asyncio.run(recalculate(sandbox, [b"deck"], "deck.pptx")) == [None]
    assert sandbox.conversions == []


def test_the_task_scores_its_submission_with_the_recalculated_copy(monkeypatch):
    metadata = _metadata([ANSWER])

    class Sandbox:
        files: dict[str, bytes] = {}

        async def __aenter__(self):
            return self

        async def __aexit__(self, *exc):
            return False

        async def write_file(self, path, content):
            self.files[path] = content

        async def exec(self, argv):
            return SimpleNamespace(exit_code=0 if argv[-1] in self.files else 1)

        async def read_file(self, path):
            return self.files[path]

    class Agent:
        async def run(self, *, sandbox, messages):
            sandbox.files["/workspace/book.xlsx"] = SUBMITTED
            return AgentResult(finished=True)

    seen = {}

    async def fake_recalculate(sandbox, artifacts, target_name):
        seen["artifacts"] = list(artifacts)
        return [RECALCULATED for _ in artifacts]

    def fake_compute_reward(artifact, received, recalculated=None, deadline=None):
        seen["recalculated"] = recalculated
        return compute_reward(artifact, received, recalculated, deadline)

    async def inline_to_thread(function, *args, **kwargs):
        return function(*args, **kwargs)

    sandbox = Sandbox()
    task = OfficeRLTask(OfficeRLTaskConfig(sandbox={"provider": "local"}, prompt=[], metadata=metadata))
    monkeypatch.setattr(task, "build_sandbox", lambda: sandbox)
    monkeypatch.setattr(task, "build_agent", Agent)
    monkeypatch.setattr(task_module, "recalculate", fake_recalculate)
    monkeypatch.setattr(task_module, "compute_reward", fake_compute_reward)
    monkeypatch.setattr(task_module.asyncio, "to_thread", inline_to_thread)

    result = asyncio.run(task.run())

    assert seen["artifacts"] == [SUBMITTED]
    assert seen["recalculated"] == RECALCULATED
    assert result.reward == 1.0
    assert result.extra_info["recalculated"] is True
