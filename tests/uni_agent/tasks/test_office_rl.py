from __future__ import annotations

import asyncio
import base64
import json
import time
from types import SimpleNamespace

import pytest

import uni_agent.tasks.office_rl.task as task_module
from uni_agent.agents.base import AgentResult
from uni_agent.tasks.office_rl.preprocess import build_rows
from uni_agent.tasks.office_rl.task import OfficeRLTask, OfficeRLTaskConfig


def _officerl_rules_task(target_name: str = "PPT.pptx") -> dict:
    return {
        "target_files": {"PPT": {"id": "test", "name": target_name, "type": "3"}},
        "rules": {"PPT": []},
    }


def _write_task(root, *, instance_id: str, downloads: list[str], target_name: str = "PPT.pptx") -> None:
    task = {
        "id": instance_id,
        "instruction": "Create the requested presentation.",
        "config": [
            {
                "type": "download",
                "parameters": {
                    "files": [
                        {"url": f"http://localhost/{name}", "path": f"/home/user/Desktop/{name}"} for name in downloads
                    ]
                },
            }
        ],
        "evaluator": {
            "options": {
                "app": "PPT",
                "officerl_rules_task": _officerl_rules_task(target_name),
            }
        },
    }
    (root / "generated_tasks").mkdir(parents=True)
    (root / "generated_tasks" / f"{instance_id}.json").write_text(json.dumps(task), encoding="utf-8")


@pytest.mark.parametrize("empty_target_placeholder", [False, True])
def test_preprocess_packages_configured_sources_and_allows_missing_target(tmp_path, empty_target_placeholder):
    root = tmp_path / "generation"
    instance_id = "new-presentation"
    _write_task(root, instance_id=instance_id, downloads=["PPT素材.docx", "Logo.jpg", "PPT.pptx"])

    input_dir = root / "file" / instance_id
    input_dir.mkdir(parents=True)
    (input_dir / "PPT素材.docx").write_bytes(b"source document")
    (input_dir / "logo.jpg").write_bytes(b"source image")
    if empty_target_placeholder:
        (input_dir / "PPT.pptx").write_bytes(b"")
    (input_dir / "unrelated.xlsx").write_bytes(b"not configured")

    [row] = build_rows(root)
    task_config = row["extra_info"]["tools_kwargs"]["task"]
    metadata = task_config["metadata"]

    assert [seed_file["name"] for seed_file in metadata["seed_files"]] == ["PPT素材.docx", "Logo.jpg"]
    assert [base64.b64decode(seed_file["content_b64"]) for seed_file in metadata["seed_files"]] == [
        b"source document",
        b"source image",
    ]

    # The row carries the user message and nothing else: the system prompt is the Task's, composed
    # at run time from its config, because a baked one froze at the revision that built the pool.
    assert [message["role"] for message in row["prompt"]] == ["user"]

    user_prompt = next(message["content"] for message in row["prompt"] if message["role"] == "user")
    assert "/workspace/Logo.jpg" in user_prompt
    assert "/workspace/PPT素材.docx" in user_prompt
    assert "<target_file>\n/workspace/PPT.pptx\n</target_file>" in user_prompt
    assert "unrelated.xlsx" not in user_prompt


@pytest.mark.parametrize("initial_target", [None, b"existing presentation"])
def test_task_uploads_all_seed_files_and_scores_created_target(monkeypatch, initial_target):
    seed_files = [
        {
            "name": "PPT素材.docx",
            "content_b64": base64.b64encode(b"source document").decode("ascii"),
        }
    ]
    if initial_target is not None:
        seed_files.append(
            {
                "name": "PPT.pptx",
                "content_b64": base64.b64encode(initial_target).decode("ascii"),
            }
        )
    metadata = {
        "instance_id": "presentation",
        "app": "PPT",
        "target_name": "PPT.pptx",
        "seed_files": seed_files,
        "officerl_rules_task_json": json.dumps(_officerl_rules_task()),
    }

    class FakeSandbox:
        def __init__(self):
            self.files: dict[str, bytes] = {}

        async def __aenter__(self):
            return self

        async def __aexit__(self, exc_type, exc, tb):
            return False

        async def write_file(self, path, content):
            self.files[path] = content

        async def exec(self, argv):
            return SimpleNamespace(exit_code=0 if argv[-1] in self.files else 1)

        async def read_file(self, path):
            return self.files[path]

    class FakeAgent:
        async def run(self, *, sandbox, messages):
            assert sandbox.files["/workspace/PPT素材.docx"] == b"source document"
            assert sandbox.files.get("/workspace/PPT.pptx") == initial_target
            sandbox.files["/workspace/PPT.pptx"] = b"created presentation"
            return AgentResult(finished=True)

    def fake_compute_reward(artifact, received_metadata, recalculated=None, deadline=None):
        assert artifact == b"created presentation"
        assert received_metadata == metadata
        assert recalculated is None
        assert deadline is not None and deadline > time.monotonic()
        return 1.0, {"resolved": True, "metric_error": False}

    async def inline_to_thread(function, *args, **kwargs):
        return function(*args, **kwargs)

    sandbox = FakeSandbox()
    config = OfficeRLTaskConfig(
        sandbox={"provider": "local"},
        prompt=[{"role": "user", "content": "create it"}],
        metadata=metadata,
    )
    task = OfficeRLTask(config)
    monkeypatch.setattr(task, "build_sandbox", lambda: sandbox)
    monkeypatch.setattr(task, "build_agent", FakeAgent)
    monkeypatch.setattr(task_module, "compute_reward", fake_compute_reward)
    monkeypatch.setattr(task_module.asyncio, "to_thread", inline_to_thread)

    result = asyncio.run(task.run())

    assert result.reward == 1.0
    assert result.accuracy == 1.0
    assert result.finished is True
    assert result.extra_info == {
        "resolved": True,
        "metric_error": False,
        "turn_issues": {},
        "turn_labels": [],
    }


def test_an_episode_that_ran_out_of_steps_posts_the_step_cap_label(monkeypatch):
    # The agent's termination reason reaches the label list, on the last assistant message, which is
    # what the trainer's step_cap_score_scale reads; the episode is still scored on its document.
    metadata = {
        "instance_id": "presentation",
        "app": "PPT",
        "target_name": "PPT.pptx",
        "seed_files": [{"name": "PPT.pptx", "content_b64": base64.b64encode(b"seed").decode("ascii")}],
        "officerl_rules_task_json": json.dumps(_officerl_rules_task()),
    }

    def call(command: str) -> dict:
        return {"id": command, "function": {"name": "bash", "arguments": json.dumps({"command": command})}}

    class FakeSandbox:
        def __init__(self):
            self.files: dict[str, bytes] = {}

        async def __aenter__(self):
            return self

        async def __aexit__(self, exc_type, exc, tb):
            return False

        async def write_file(self, path, content):
            self.files[path] = content

        async def exec(self, argv):
            return SimpleNamespace(exit_code=0 if argv[-1] in self.files else 1)

        async def read_file(self, path):
            return self.files[path]

    class FakeAgent:
        async def run(self, *, sandbox, messages):
            transcript = [
                {"role": "assistant", "tool_calls": [call("python3 edit.py")]},
                {"role": "tool", "content": "Observation:\n[exit code: 0]\n[stdout]\nsaved"},
                {"role": "assistant", "tool_calls": [call("python3 check.py")]},
                {"role": "tool", "content": "Observation:\n[exit code: 0]\n[stdout]\nok"},
            ]
            return AgentResult(transcript=transcript, info={"termination_reason": "max_steps"}, finished=False)

    async def inline_to_thread(function, *args, **kwargs):
        return function(*args, **kwargs)

    sandbox = FakeSandbox()
    task = OfficeRLTask(OfficeRLTaskConfig(sandbox={"provider": "local"}, prompt=[], metadata=metadata))
    monkeypatch.setattr(task, "build_sandbox", lambda: sandbox)
    monkeypatch.setattr(task, "build_agent", FakeAgent)
    monkeypatch.setattr(
        task_module, "compute_reward", lambda *args, **kwargs: (0.5, {"resolved": False, "metric_error": False})
    )
    monkeypatch.setattr(task_module.asyncio, "to_thread", inline_to_thread)

    result = asyncio.run(task.run())

    assert result.reward == 0.5
    assert result.finished is False
    assert result.extra_info["turn_labels"] == [{"assistant_index": 1, "issue": "step_cap"}]
    assert result.extra_info["turn_issues"] == {}  # an episode property, not a tallied tool-call issue
