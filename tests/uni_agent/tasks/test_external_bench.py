from __future__ import annotations

import ast
import asyncio
import base64
import hashlib
import json
import re
from pathlib import Path
from types import SimpleNamespace

import pytest

from uni_agent.agents.base import AgentResult
from uni_agent.tasks import TaskConfigResolver, get_task
from uni_agent.tasks.external_bench import officeval, ppteval, spreadsheetbench, wordeval
from uni_agent.tasks.external_bench.pool import make_row
from uni_agent.tasks.external_bench.task import (
    ExternalBenchTask,
    ExternalBenchTaskConfig,
    changed_files,
    episode_key,
    session_name,
)

THIRD_PARTY = Path(__file__).resolve().parents[3] / "third_party"

GATEWAY = "http://gateway:8000/sessions/session-sample-7-rollout-2-0123abcd/v1"


def _metadata(**overrides) -> dict:
    row = make_row(
        benchmark="demo",
        instance_id="t-1",
        user_message="do it",
        seed_files={"/workspace/in.xlsx": b"input bytes", "/home/user/Desktop/pic.png": b"png"},
        collect=["/workspace/output/out.xlsx", "/home/user/.config/settings.xcu"],
        record={"input_sha256": "abc"},
    )
    return {**row["extra_info"]["tools_kwargs"]["task"]["metadata"], **overrides}


class FakeSandbox:
    def __init__(self):
        self.files: dict[str, bytes] = {}
        self.dirs: list[str] = []
        # What the snapshot reports per file, [size, mtime_ns, ctime_ns]; a write moves the times on.
        self.stats: dict[str, list[int]] = {}
        self.clock = 0

    async def __aenter__(self):
        return self

    async def __aexit__(self, exc_type, exc, tb):
        return False

    async def write_file(self, path, content):
        self.files[path] = content
        self.clock += 1
        self.stats[path] = [len(content), self.clock, self.clock]

    async def exec(self, argv):
        if argv[:2] == ["mkdir", "-p"]:
            self.dirs += argv[2:]
            return SimpleNamespace(exit_code=0)
        if argv[0] == "python3":
            root = argv[-1].rstrip("/") + "/"
            listed = {path: stats for path, stats in self.stats.items() if path.startswith(root)}
            return SimpleNamespace(exit_code=0, stdout=json.dumps(listed), stderr="")
        assert argv[:2] == ["test", "-f"]
        return SimpleNamespace(exit_code=0 if argv[2] in self.files else 1)

    async def read_file(self, path):
        return self.files[path]


def _task(tmp_path, *, base_url=GATEWAY, output="made", agent_budgets=None, agent=None):
    sandbox = FakeSandbox()

    class FakeAgent:
        async def run(self, *, sandbox, messages):
            assert messages[0]["role"] == "system"
            assert messages[1:] == [{"role": "user", "content": "do it"}]
            assert sandbox.files["/workspace/in.xlsx"] == b"input bytes"
            assert "/workspace/output" in sandbox.dirs
            sandbox.files["/workspace/output/out.xlsx"] = output.encode()
            transcript = [*messages, {"role": "assistant", "content": "done"}]
            return AgentResult(
                finished=not agent_budgets,
                transcript=transcript,
                info={
                    "steps": 5,
                    "num_tool_calls": 6,
                    "timeouts": 0,
                    "errors": 1,
                    "termination_reason": "time_limit" if agent_budgets else "finished",
                },
            )

    config = ExternalBenchTaskConfig(
        sandbox={"provider": "local"},
        agent={**(agent or {"name": "react"}), "model": {"base_url": base_url}},
        prompt=[{"role": "user", "content": "do it"}],
        metadata=_metadata(),
        output_dir=str(tmp_path),
        agent_budgets=agent_budgets or {},
    )
    task = ExternalBenchTask(config)
    task.build_sandbox = lambda: sandbox
    task.build_agent = FakeAgent
    return task


def test_keys_come_from_the_gateway_session_and_fall_back_to_a_fresh_one():
    assert session_name(GATEWAY) == "session-sample-7-rollout-2-0123abcd"
    assert episode_key(session_name(GATEWAY)) == "rollout-2"
    # Behind a bare endpoint there is no session to name the episode.
    assert session_name("https://openrouter.ai/api/v1") == ""
    first, second = episode_key(""), episode_key("")
    assert first.startswith("ep-") and second.startswith("ep-") and first != second


def test_episode_keeps_collected_files_and_a_record_naming_what_is_missing(tmp_path):
    result = asyncio.run(_task(tmp_path).run())

    episode = tmp_path / "episodes" / "t-1" / "rollout-2"
    assert (episode / "files/workspace/output/out.xlsx").read_bytes() == b"made"
    record = json.loads((episode / "episode.json").read_text())
    assert record["collected"] == ["/workspace/output/out.xlsx"]
    assert record["missing"] == ["/home/user/.config/settings.xcu"]
    assert record["episode_key"] == "rollout-2"
    assert record["finished"] is True
    assert record["steps"] == 5 and record["errors"] == 1
    assert record["record"] == {"input_sha256": "abc"}
    assert not list(episode.glob("*.partial"))
    transcript = json.loads((episode / "transcript.json").read_text())
    assert [message["role"] for message in transcript] == ["system", "user", "assistant"]
    assert transcript[-1]["content"] == "done"

    # No score: the benchmark's scorer produces it from the directory.
    assert result.reward is None
    assert result.finished is True
    assert result.extra_info["delivered"] is False
    assert result.extra_info["score_source"] == "external"


def test_a_kept_episode_is_skipped_on_resubmit(tmp_path):
    asyncio.run(_task(tmp_path).run())
    again = asyncio.run(_task(tmp_path, output="second").run())

    assert again.skipped is True
    kept = tmp_path / "episodes" / "t-1" / "rollout-2" / "files/workspace/output/out.xlsx"
    assert kept.read_bytes() == b"made"


def test_endpoint_episodes_never_collide_or_resume(tmp_path):
    for _ in range(2):
        assert asyncio.run(_task(tmp_path, base_url="https://api.invalid/v1").run()).skipped is False
    assert len(list((tmp_path / "episodes" / "t-1").glob("ep-*/episode.json"))) == 2


def test_default_output_dir_follows_the_run(monkeypatch, tmp_path):
    monkeypatch.setenv("REPO_ROOT", str(tmp_path))
    monkeypatch.setenv("UNI_AGENT_RUN_ID", "20260101_000000")
    monkeypatch.delenv("UNI_AGENT_RUN_NAME", raising=False)
    task = _task(tmp_path)
    task.config.output_dir = ""
    asyncio.run(task.run())
    assert (tmp_path / ".runtime/external_bench/demo/20260101_000000/episodes/t-1/rollout-2/episode.json").is_file()


def test_run_name_names_the_output_dir_over_the_run_id(monkeypatch, tmp_path):
    """`eval_bench.sh` sets a readable `<policy>_<run id>` name; the task honours it over the stamp."""
    monkeypatch.setenv("REPO_ROOT", str(tmp_path))
    monkeypatch.setenv("UNI_AGENT_RUN_ID", "20260101_000000")
    monkeypatch.setenv("UNI_AGENT_RUN_NAME", "Qwen3.5-9B_20260101_000000")
    task = _task(tmp_path)
    task.config.output_dir = ""
    asyncio.run(task.run())
    run = tmp_path / ".runtime/external_bench/demo/Qwen3.5-9B_20260101_000000"
    assert (run / "episodes/t-1/rollout-2/episode.json").is_file()


def test_row_resolves_against_the_shared_task_base():
    """The pool row, the `external_bench` entry and the runtime model make a valid task config:
    the config refuses unknown fields, so a row or override that drifted fails here."""
    row = make_row(benchmark="demo", instance_id="t", user_message="m", seed_files={}, collect=[])
    resolved = TaskConfigResolver.from_file("examples/office_rl/task_config_docker.yaml").resolve(
        row["extra_info"]["tools_kwargs"]["task"],
        runtime_model={"base_url": GATEWAY, "api_key": "k", "model_name": "m"},
    )
    task = get_task(resolved)
    assert isinstance(task, ExternalBenchTask)
    assert task.config.sandbox.image == "officerl-sandbox:v2-lo26.2.4.2"
    assert task.config.agent.max_steps == 150


@pytest.mark.parametrize(
    ("benchmark", "max_steps", "time_limit_s"),
    [("officeval", 200, None), ("ppteval", None, 1800), ("spreadsheetbench", 150, None), ("wordeval", 150, None)],
)
def test_each_benchmark_runs_on_its_official_budget(benchmark, max_steps, time_limit_s):
    row = make_row(benchmark=benchmark, instance_id="t", user_message="m", seed_files={}, collect=[])
    resolved = TaskConfigResolver.from_file("examples/office_rl/task_config_docker.yaml").resolve(
        row["extra_info"]["tools_kwargs"]["task"],
        runtime_model={"base_url": GATEWAY, "api_key": "k", "model_name": "m"},
    )
    agent = get_task(resolved).config.agent
    assert (agent.max_steps, agent.time_limit_s) == (max_steps, time_limit_s)
    # The budget replaces those fields only; the rest of the shared agent, the endpoint included, stays.
    assert agent.model.max_total_tokens == 253952
    assert agent.model.base_url == GATEWAY


def test_a_budget_naming_a_field_the_agent_lacks_is_refused():
    with pytest.raises(ValueError, match="max_step"):
        ExternalBenchTaskConfig(
            sandbox={"provider": "local"},
            agent={"name": "react"},
            metadata={"benchmark": "demo"},
            agent_budgets={"demo": {"max_step": 200}},
        )


def test_the_record_says_what_budget_the_episode_ran_under(tmp_path):
    asyncio.run(_task(tmp_path, agent_budgets={"demo": {"max_steps": None, "time_limit_s": 1800}}).run())

    record = json.loads((tmp_path / "episodes/t-1/rollout-2/episode.json").read_text())
    assert record["budget"] == {"max_steps": None, "time_limit_s": 1800}
    assert record["termination_reason"] == "time_limit"


def test_a_claude_code_episode_records_its_budget_in_its_own_fields(tmp_path):
    agent = {"name": "claude_code", "max_turns": 150, "run_timeout": 14400}
    asyncio.run(_task(tmp_path, agent=agent, agent_budgets={"demo": {"max_turns": None, "run_timeout": 1800}}).run())

    record = json.loads((tmp_path / "episodes/t-1/rollout-2/episode.json").read_text())
    assert record["budget"] == {"max_turns": None, "run_timeout": 1800}


def _ssb_dataset(root: Path) -> None:
    items = [
        {"id": 101, "instruction": "Sum A.", "spreadsheet_path": "spreadsheet/101",
         "instruction_type": "Cell-Level Manipulation", "answer_position": "B1"},
        {"id": "13-1", "instruction": "Sort.", "spreadsheet_path": "spreadsheet/13-1",
         "instruction_type": "Sheet-Level Manipulation", "answer_position": "'LISTS'!A3:D32", "answer_sheet": "LISTS"},
    ]
    (root / "spreadsheet/101").mkdir(parents=True)
    (root / "spreadsheet/101/1_101_init.xlsx").write_bytes(b"init 101")
    (root / "spreadsheet/101/1_101_golden.xlsx").write_bytes(b"golden")
    # Five Verified tasks name their files without the numbered prefix.
    (root / "spreadsheet/13-1").mkdir(parents=True)
    (root / "spreadsheet/13-1/initial.xlsx").write_bytes(b"init 13-1")
    (root / "spreadsheet/13-1/golden.xlsx").write_bytes(b"golden")
    (root / "dataset.json").write_text(json.dumps(items))


def test_spreadsheetbench_rows_carry_inputs_and_the_official_fields_but_no_golden(tmp_path):
    _ssb_dataset(tmp_path)
    rows = spreadsheetbench.build_rows(tmp_path)

    assert [row["data_source"] for row in rows] == ["spreadsheetbench", "spreadsheetbench"]
    meta = [row["extra_info"]["tools_kwargs"]["task"]["metadata"] for row in rows]
    assert [m["instance_id"] for m in meta] == ["101", "13-1"]
    assert meta[1]["seed_files"] == [
        {"path": "/workspace/1_13-1_init.xlsx", "content_b64": base64.b64encode(b"init 13-1").decode()}
    ]
    assert meta[1]["collect"] == ["/workspace/output/1_13-1_output.xlsx"]
    message = rows[1]["prompt"][0]["content"]
    for field in ("### instruction\nSort.", "### answer_position\n'LISTS'!A3:D32",
                  "### instruction_type\nSheet-Level Manipulation",
                  "### spreadsheet_path\n/workspace/1_13-1_init.xlsx",
                  "### output_path\n/workspace/output/1_13-1_output.xlsx"):
        assert field in message
    assert b"golden" not in json.dumps(rows).encode()
    assert base64.b64encode(b"golden").decode() not in json.dumps(rows)


NOTEBOOK = Path("examples/external_bench/bench_pools.ipynb")


def test_pool_notebook_compiles_and_calls_names_the_library_has():
    from uni_agent.tasks.external_bench import pool

    modules = {
        "pool": pool, "ppteval": ppteval, "spreadsheetbench": spreadsheetbench, "officeval": officeval,
        "wordeval": wordeval,
    }
    cells = json.loads(NOTEBOOK.read_text(encoding="utf-8"))["cells"]
    missing = []
    for index, cell in enumerate(cells):
        if cell["cell_type"] != "code":
            continue
        tree = ast.parse("".join(cell["source"]), filename=f"{NOTEBOOK.name}[{index}]")
        for node in ast.walk(tree):
            if isinstance(node, ast.Attribute) and isinstance(node.value, ast.Name) and node.value.id in modules:
                if not hasattr(modules[node.value.id], node.attr):
                    missing.append(f"{node.value.id}.{node.attr}")
    assert missing == []


@pytest.mark.parametrize("path", ["examples/office_rl/configs/officerl_9b_external_bench_eval.yaml"])
def test_bench_eval_config_names_itself_after_its_file(path):
    import yaml

    config = yaml.safe_load(Path(path).read_text(encoding="utf-8"))
    assert config["trainer"]["experiment_name"] == Path(path).stem
    assert config["defaults"][0] == "officerl_9b_eval"


def _ppteval_checkout(root: Path) -> None:
    """The parts of a PPT-Eval checkout the builder reads: the registry, one hydrated deck, and the
    two source files its prompt and output instructions come out of."""
    (root / "task_registry").mkdir(parents=True)
    (root / "task_registry/tasks.json").write_text(json.dumps({
        "Deck [Autosaved]-001": {"goal": "  Bold the title.  ", "rubric_path": "task_registry/rubrics/x.json",
                                 "tags": ["powerpoint"], "misc": {"difficulty": "Easy"},
                                 "file_path": "data/files/PowerPoint/Deck [Autosaved].pptx"},
    }))
    (root / "data/files/PowerPoint").mkdir(parents=True)
    (root / "data/files/PowerPoint/Deck [Autosaved].pptx").write_bytes(b"hydrated deck")
    (root / "ppteval/environments").mkdir(parents=True)
    (root / "ppteval/environments/cli_workspace_environment.py").write_text(
        'import logging\nOUTPUT_INSTRUCTIONS_TEMPLATE = """in: inputs/{input_filename} out: output/{output_filename}"""\n'
    )
    (root / "ppteval/agents/cli").mkdir(parents=True)
    (root / "ppteval/agents/cli/base.py").write_text(
        "class CLIAgent:\n    def _build_prompt(self, state):\n        return (\n"
        '            "Read TASK.md and "\n            "OUTPUT_INSTRUCTIONS.md."\n        )\n'
    )


def test_ppteval_rows_rebuild_the_cli_workspace_from_the_checkout(tmp_path):
    import hashlib

    _ppteval_checkout(tmp_path)
    (row,) = ppteval.build_rows(tmp_path)
    meta = row["extra_info"]["tools_kwargs"]["task"]["metadata"]
    seeds = {s["path"]: base64.b64decode(s["content_b64"]).decode() for s in meta["seed_files"] if "content_b64" in s}

    assert row["prompt"][0]["content"] == "Read TASK.md and OUTPUT_INSTRUCTIONS.md."
    (deck,) = [seed for seed in meta["seed_files"] if seed["path"] == "/workspace/inputs/Deck [Autosaved].pptx"]
    assert deck["host_path"] == str((tmp_path / "data/files/PowerPoint/Deck [Autosaved].pptx").resolve())
    assert "content_b64" not in deck
    assert seeds["/workspace/OUTPUT_INSTRUCTIONS.md"] == (
        "in: inputs/Deck [Autosaved].pptx out: output/Deck [Autosaved]-001.pptx"
    )
    assert seeds["/workspace/TASK.md"].startswith("# Task: Deck [Autosaved]-001\n\n## Goal\n\nBold the title.\n")
    assert meta["collect"] == ["/workspace/output/Deck [Autosaved]-001.pptx"]
    assert meta["record"] == {
        "input_file": "data/files/PowerPoint/Deck [Autosaved].pptx",
        "input_sha256": hashlib.sha256(b"hydrated deck").hexdigest(),
    }


def test_ppteval_refuses_an_unhydrated_input(tmp_path):
    _ppteval_checkout(tmp_path)
    (tmp_path / "data/files/PowerPoint/Deck [Autosaved].pptx").unlink()
    with pytest.raises(FileNotFoundError, match="hydrate"):
        ppteval.build_rows(tmp_path)


def test_ppteval_task_md_matches_the_official_builder():
    """`_build_task_md` is a method, so it is restated rather than read from source; this pins the
    restatement to the checkout's own lines."""
    source = THIRD_PARTY / "ppteval/ppteval/environments/cli_workspace_environment.py"
    if not source.is_file():
        pytest.skip("third_party/ppteval is not checked out (git submodule update --init)")
    official = ast.parse(source.read_text())
    (method,) = [n for n in ast.walk(official) if isinstance(n, ast.FunctionDef) and n.name == "_build_task_md"]
    literals = [c.value for c in ast.walk(method) if isinstance(c, ast.Constant) and isinstance(c.value, str)]
    ours = ppteval.task_md("ID", "GOAL").split("\n")
    for literal in literals:
        if literal not in ("\n",):
            assert any(literal.replace("{self.task.task_id}", "ID") in line for line in ours), literal


def test_host_seeds_are_read_at_run_time_and_refused_once_changed(tmp_path):
    from uni_agent.tasks.external_bench.task import seed_content

    deck = tmp_path / "deck.pptx"
    deck.write_bytes(b"v1")
    row = make_row(benchmark="demo", instance_id="t", user_message="m", seed_files={"/workspace/a.md": b"a"},
                   host_files={"/workspace/inputs/deck.pptx": deck}, collect=[])
    seeds = row["extra_info"]["tools_kwargs"]["task"]["metadata"]["seed_files"]
    # What a parquet round trip does to a list of structs with different keys.
    seeds = [{"path": None, "content_b64": None, "host_path": None, "sha256": None, **seed} for seed in seeds]
    assert [seed_content(seed) for seed in seeds] == [b"a", b"v1"]
    deck.write_bytes(b"v2")
    with pytest.raises(RuntimeError, match="changed since the pool was built"):
        seed_content(seeds[1])


def test_host_seeds_inside_the_repo_are_recorded_relative_to_it(tmp_path, monkeypatch):
    """A pool built where the repository is at one path reads its inputs where it is at another."""
    from uni_agent.tasks.external_bench.task import seed_content

    built, moved = tmp_path / "built", tmp_path / "moved"
    for root in (built, moved):
        (root / "third_party/bench").mkdir(parents=True)
        (root / "third_party/bench/deck.pptx").write_bytes(b"deck")
    outside = tmp_path / "hub/deck.pptx"
    outside.parent.mkdir()
    outside.write_bytes(b"hub")
    monkeypatch.setenv("REPO_ROOT", str(built))
    host_files = {"/workspace/a.pptx": built / "third_party/bench/deck.pptx", "/workspace/b.pptx": outside}
    row = make_row(benchmark="demo", instance_id="t", user_message="m", seed_files={}, collect=[], host_files=host_files)
    seeds = row["extra_info"]["tools_kwargs"]["task"]["metadata"]["seed_files"]
    assert [seed["host_path"] for seed in seeds] == ["third_party/bench/deck.pptx", str(outside.resolve())]
    monkeypatch.setenv("REPO_ROOT", str(moved))
    assert [seed_content(seed) for seed in seeds] == [b"deck", b"hub"]


def test_prepare_steps_run_before_the_agent_and_a_failing_one_stops_the_episode(tmp_path):
    task = _task(tmp_path)
    task.config.metadata["prepare"] = [["true"], ["false"]]
    sandbox = task.build_sandbox()
    ran = []

    async def exec_(argv):
        ran.append(argv)
        if argv[:2] == ["mkdir", "-p"]:
            return SimpleNamespace(exit_code=0, stderr="")
        return SimpleNamespace(exit_code=0 if argv == ["true"] else 1, stderr="boom")

    sandbox.exec = exec_
    with pytest.raises(RuntimeError, match="prepare step"):
        asyncio.run(task.run())
    assert ran[-2:] == [["true"], ["false"]]


def test_an_absent_optional_path_is_not_missing(tmp_path):
    task = _task(tmp_path)
    task.config.metadata["optional"] = ["/home/user/.config/settings.xcu"]
    result = asyncio.run(task.run())
    record = json.loads((tmp_path / "episodes/t-1/rollout-2/episode.json").read_text())
    assert record["missing"] == [] and result.extra_info["delivered"] is True


def test_changed_files_are_the_new_and_touched_ones_with_a_wanted_extension():
    before = {"/workspace/a.docx": [1, 10, 10], "/workspace/b.xlsx": [1, 10, 10], "/workspace/c.pptx": [1, 10, 10]}
    after = {
        "/workspace/a.docx": [1, 10, 10],  # untouched
        "/workspace/b.xlsx": [1, 20, 20],  # re-saved, same size
        "/workspace/c.pptx": [1, 10, 30],  # only its metadata changed
        "/workspace/new/D.PDF": [5, 40, 40],  # new, in a subdirectory, upper-case extension
        "/workspace/script.py": [5, 40, 40],  # not an Office file
    }
    assert changed_files(before, after, [".docx", ".xlsx", ".pptx", ".pdf"]) == [
        "/workspace/b.xlsx", "/workspace/c.pptx", "/workspace/new/D.PDF"
    ]


def _changed_task(tmp_path, edits):
    """An episode whose row reads back what changed under /workspace; ``edits`` is what the agent writes."""
    task = _task(tmp_path)
    task.config.metadata = {
        **_metadata(),
        "collect": [],
        "collect_changed": {"root": "/workspace", "extensions": [".xlsx", ".docx"]},
        "seed_files": [{"path": "/workspace/in.xlsx", "content_b64": base64.b64encode(b"input bytes").decode()},
                       {"path": "/workspace/keep.docx", "content_b64": base64.b64encode(b"keep").decode()}],
    }

    class Agent:
        async def run(self, *, sandbox, messages):
            for path, content in edits.items():
                await sandbox.write_file(path, content)
            return AgentResult(finished=True, transcript=messages, info={})

    task.build_agent = Agent
    return task


def test_changed_outputs_are_read_back_with_their_modification_times(tmp_path):
    result = asyncio.run(_changed_task(tmp_path, {
        "/workspace/in.xlsx": b"edited in place", "/workspace/report.docx": b"new", "/workspace/notes.py": b"x",
    }).run())

    episode = tmp_path / "episodes" / "t-1" / "rollout-2"
    record = json.loads((episode / "episode.json").read_text())
    assert record["collected"] == ["/workspace/in.xlsx", "/workspace/report.docx"]
    assert (episode / "files/workspace/in.xlsx").read_bytes() == b"edited in place"
    assert not (episode / "files/workspace/keep.docx").exists()
    assert record["mtime_ns"] == {"/workspace/in.xlsx": 3, "/workspace/report.docx": 4}
    assert record["missing"] == [] and result.extra_info["delivered"] is True


def test_an_episode_that_changed_nothing_delivered_nothing(tmp_path):
    result = asyncio.run(_changed_task(tmp_path, {"/workspace/notes.py": b"x"}).run())
    record = json.loads((tmp_path / "episodes/t-1/rollout-2/episode.json").read_text())
    assert record["collected"] == [] and record["mtime_ns"] == {}
    assert result.extra_info["delivered"] is False


def _officeval_checkout(root: Path, dataset: Path) -> None:
    """The parts of an OfficeVal checkout and dataset snapshot the builder reads."""
    (root / "officeval_runner/src").mkdir(parents=True)
    (root / "officeval_runner/src/runner.py").write_text(
        "from __future__ import annotations\nfrom .workspace import TaskSpec\n\n"
        "def build_task_prompt(task: TaskSpec) -> str:\n"
        '    return (\n        "Do this in /workspace:\\n\\n"\n        f"{task.instruction}\\n\\nKeep it there."\n    )\n'
    )
    (root / "officeval_runner/src/workspace.py").write_text('import re\nOFFICE_EXTENSIONS = {".docx", ".pdf"}\n')
    (dataset / "tasks").mkdir(parents=True)
    (dataset / "task-en").mkdir(parents=True)
    for language, instruction in (("tasks", "改一下"), ("task-en", "Edit it")):
        (dataset / language / "officeval_007.json").write_text(json.dumps({
            "id": "officeval_007", "instruction": instruction, "operation_intent": "Reformat", "domain": "Other",
            "origin_files": [{"url": "https://x/a.docx", "dest": "a.docx"}, {"url": "https://x/p.png", "dest": "img/p.png"}],
        }))
    (dataset / "task_files/officeval_007/img").mkdir(parents=True)
    (dataset / "task_files/officeval_007/a.docx").write_bytes(b"docx")
    (dataset / "task_files/officeval_007/img/p.png").write_bytes(b"png")


def test_officeval_rows_seed_the_inputs_and_read_back_what_changed(tmp_path):
    _officeval_checkout(tmp_path / "ov", tmp_path / "snap")
    (row,) = officeval.build_rows(tmp_path / "ov", tmp_path / "snap")
    meta = row["extra_info"]["tools_kwargs"]["task"]["metadata"]

    assert meta["instance_id"] == "officeval_007" and row["data_source"] == "officeval"
    assert row["prompt"][0]["content"] == "Do this in /workspace:\n\n改一下\n\nKeep it there."
    assert [seed["path"] for seed in meta["seed_files"]] == ["/workspace/a.docx", "/workspace/img/p.png"]
    assert all("host_path" in seed and "content_b64" not in seed for seed in meta["seed_files"])
    assert meta["collect"] == []
    assert meta["collect_changed"] == {"root": "/workspace", "extensions": [".docx", ".pdf"]}
    assert meta["operation_intent"] == "Reformat" and meta["domain"] == "Other"
    assert meta["record"] == {"dataset": str(tmp_path / "snap"), "language": "zh"}

    (english,) = officeval.build_rows(tmp_path / "ov", tmp_path / "snap", language="en")
    assert "Edit it" in english["prompt"][0]["content"]


def test_officeval_refuses_inputs_it_has_not_fetched(tmp_path):
    _officeval_checkout(tmp_path / "ov", tmp_path / "snap")
    (tmp_path / "snap/task_files/officeval_007/a.docx").unlink()
    with pytest.raises(FileNotFoundError, match="prepare_dataset"):
        officeval.build_rows(tmp_path / "ov", tmp_path / "snap")


def test_officeval_prompt_and_extensions_come_out_of_the_real_checkout():
    root = THIRD_PARTY / "OmegaUse-OfficeVal"
    if not (root / "officeval_runner").is_dir():
        pytest.skip("third_party/OmegaUse-OfficeVal is not checked out (git submodule update --init)")
    prompt = officeval._function(root / "officeval_runner/src/runner.py", "build_task_prompt")
    assert "INSTRUCTION" in prompt(SimpleNamespace(instruction="INSTRUCTION"))
    extensions = officeval._constant(root / "officeval_runner/src/workspace.py", "OFFICE_EXTENSIONS")
    assert {".docx", ".xlsx", ".pptx", ".pdf"} <= extensions
    source = root / "officeval_runner/prepare_dataset.py"
    assert officeval._constant(source, "DEFAULT_DATASET_REPO_ID") == "baidu-frontier-research/OmegaUse-OfficeVal"


def _followup_task(tmp_path, first_edits, *, first_reason="finished", agent=None):
    """A clarification episode: the first run writes ``first_edits`` and asks; the second, if the
    reply is sent, writes the deliverable. Returns the task and the messages each run was given."""
    task = _task(tmp_path, agent=agent or {"name": "react", "max_steps": 10})
    task.config.metadata = {
        **_metadata(),
        "collect": ["/workspace/output/out.xlsx"],
        "followup": {"message": "Use version B.", "root": "/workspace", "extensions": [".xlsx"]},
    }
    calls = []

    class Agent:
        async def run(self, *, sandbox, messages):
            calls.append((getattr(self, "config", None), messages))
            if len(calls) == 1:
                for path, content in first_edits.items():
                    await sandbox.write_file(path, content)
                transcript = [*messages, {"role": "assistant", "content": "Which version is approved?"}]
                info = {"steps": 3, "num_tool_calls": 2, "timeouts": 0, "errors": 0, "termination_reason": first_reason}
                return AgentResult(finished=first_reason == "finished", transcript=transcript, info=info)
            await sandbox.write_file("/workspace/output/out.xlsx", b"after reply")
            transcript = [*messages, {"role": "assistant", "content": "done"}]
            info = {"steps": 4, "num_tool_calls": 5, "timeouts": 1, "errors": 0, "termination_reason": "finished"}
            return AgentResult(finished=True, transcript=transcript, info=info)

    task.build_agent = Agent
    return task, calls


def test_the_followup_is_sent_after_a_first_turn_that_only_asked(tmp_path):
    task, calls = _followup_task(tmp_path, {})
    result = asyncio.run(task.run())

    assert len(calls) == 2
    config, messages = calls[1]
    assert messages[-2] == {"role": "assistant", "content": "Which version is approved?"}
    assert messages[-1] == {"role": "user", "content": "Use version B."}
    # The second turn gets what the first left of the episode's step budget.
    assert config.max_steps == 7
    record = json.loads((tmp_path / "episodes/t-1/rollout-2/episode.json").read_text())
    assert record["first_turn"] == {
        "reply": "Which version is approved?", "changed": [], "steps": 3, "num_tool_calls": 2,
        "termination_reason": "finished", "followup_sent": True, "not_sent": None, "sent_reply": "Use version B.",
    }
    assert (record["steps"], record["num_tool_calls"], record["timeouts"]) == (7, 7, 1)
    assert record["collected"] == ["/workspace/output/out.xlsx"] and result.extra_info["delivered"] is True
    transcript = json.loads((tmp_path / "episodes/t-1/rollout-2/transcript.json").read_text())
    assert [m["role"] for m in transcript] == ["system", "user", "assistant", "user", "assistant"]


@pytest.mark.parametrize(
    ("first_edits", "first_reason", "agent", "not_sent"),
    [
        ({"/workspace/output/out.xlsx": b"guessed"}, "finished", None, "edited_before_reply"),
        ({}, "max_steps", None, "first_turn_max_steps"),
        ({}, "finished", {"name": "claude_code"}, "agent_cannot_continue"),
    ],
)
def test_the_followup_is_withheld_from_a_first_turn_that_did_not_stop_to_ask(tmp_path, first_edits, first_reason, agent, not_sent):
    task, calls = _followup_task(tmp_path, first_edits, first_reason=first_reason, agent=agent)
    asyncio.run(task.run())

    assert len(calls) == 1
    record = json.loads((tmp_path / "episodes/t-1/rollout-2/episode.json").read_text())
    assert record["first_turn"]["followup_sent"] is False
    assert record["first_turn"]["not_sent"] == not_sent
    assert record["first_turn"]["sent_reply"] is None


def test_a_row_without_a_followup_records_no_first_turn(tmp_path):
    asyncio.run(_task(tmp_path).run())
    assert json.loads((tmp_path / "episodes/t-1/rollout-2/episode.json").read_text())["first_turn"] is None


def _wordeval_checkout(root: Path) -> None:
    """The parts of a WordEval checkout: one case per track, and an oracle the builder must not read."""
    for track, case_id in (("atomic", "case-atomic-1"), ("compositional", "case-compositional-1")):
        (root / "wordeval" / track / "inputs").mkdir(parents=True)
        (root / "wordeval" / track / "inputs/input-a.docx").write_bytes(f"input {track}".encode())
        case = {"case_id": case_id, "input_document": "inputs/input-a.docx", "instruction": f"Bold 'Target' ({track})."}
        (root / "wordeval" / track / "cases.jsonl").write_text(json.dumps(case) + "\n\n")
        (root / "wordeval" / track / "oracle.jsonl").write_text(json.dumps({**case, "reference_document": "SECRET-REFERENCE"}))


def test_wordeval_rows_rebuild_the_case_folder_from_cases_jsonl(tmp_path):
    _wordeval_checkout(tmp_path)
    atomic, compositional = wordeval.build_rows(tmp_path)
    meta = atomic["extra_info"]["tools_kwargs"]["task"]["metadata"]

    assert (meta["instance_id"], meta["track"], atomic["data_source"]) == ("case-atomic-1", "atomic", "wordeval")
    assert atomic["prompt"][0]["content"] == (
        "Bold 'Target' (atomic).\n\nThe document is /workspace/input.docx. Save the edited document as /workspace/pred.docx."
    )
    instruction, document = meta["seed_files"]
    assert instruction["path"] == "/workspace/instruction.txt"
    assert base64.b64decode(instruction["content_b64"]).decode() == "Bold 'Target' (atomic)."
    assert document["path"] == "/workspace/input.docx" and "host_path" in document and "content_b64" not in document
    assert meta["collect"] == ["/workspace/pred.docx"]
    assert meta["record"] == {"track": "atomic", "input_file": "wordeval/atomic/inputs/input-a.docx",
                              "input_sha256": hashlib.sha256(b"input atomic").hexdigest()}
    assert compositional["extra_info"]["tools_kwargs"]["task"]["metadata"]["track"] == "compositional"
    assert "SECRET-REFERENCE" not in json.dumps([atomic, compositional])


def test_wordeval_rows_cover_the_real_checkout():
    root = THIRD_PARTY / "WordEval"
    if not (root / "version.json").is_file():
        pytest.skip("third_party/WordEval is not checked out (git submodule update --init)")
    counts = json.loads((root / "version.json").read_text(encoding="utf-8"))["case_counts"]
    rows = wordeval.build_rows(root)
    tracks = [row["extra_info"]["tools_kwargs"]["task"]["metadata"]["track"] for row in rows]
    assert (len(rows), tracks.count("atomic"), tracks.count("compositional")) == (counts["total"], counts["atomic"], counts["compositional"])
