"""What an agent's sandbox holds: no command reads the config files that hold keys, Claude's sandboxed
commands lose the key variables, Claude Code keeps its state in a config dir of the run's own, and Codex
threads get no ChatGPT apps or image generation."""

from __future__ import annotations

import json
import os
from types import SimpleNamespace

import pytest

from taskgen.core.agents.claude import ClaudeBackend
from taskgen.core.agents.claude_policy import claude_code_sandbox_settings
from taskgen.core.agents.codex import CodexBackend, _find_sandbox_helper
from taskgen.core.agents.codex_policy import permission_profile_overrides
from taskgen.synth_doc import pool_generate


def test_the_claude_sandbox_denies_the_config_files_and_the_key_variables(tmp_path):
    secret = tmp_path / "config.json"
    settings = claude_code_sandbox_settings(tmp_path, network_access=False, deny_read=(secret,))
    assert settings["filesystem"] == {"denyRead": [str(secret)], "allowWrite": [str(tmp_path.resolve())]}
    denied = {item["name"]: item["mode"] for item in settings["credentials"]["envVars"]}
    assert denied["ANTHROPIC_AUTH_TOKEN"] == denied["ANTHROPIC_API_KEY"] == "deny"


def test_every_codex_profile_denies_the_auth_cache_and_the_config_files(tmp_path):
    secret = tmp_path / "config.json"
    profiles = [
        line for line in permission_profile_overrides(tmp_path / "home", (secret,)) if line.startswith("permissions.")
    ]
    assert len(profiles) == 3
    for profile in profiles:
        assert f'{json.dumps(str(secret))} = "deny"' in profile
        assert f'{json.dumps(str(tmp_path / "home" / "auth.json"))} = "deny"' in profile


def test_the_backend_is_told_to_deny_the_config_in_use_and_the_config_files_beside_it(tmp_path, monkeypatch):
    config = {
        "claude": {
            "base_url": "http://gateway",
            "auth_token": "t",
            "model": "m",
            "effort": "high",
            "max_turns": 7,
            "request_timeout": 60,
            "max_retries": 1,
        },
        "codex": {
            "auth": {"mode": "api_key", "api_key": "k", "base_url": "http://api"},
            "model": "m",
            "reasoning_effort": "high",
            "stream_idle_timeout_ms": 1000,
            "max_retries": 1,
        },
    }
    (tmp_path / "config.json").write_text(json.dumps(config), encoding="utf-8")
    (tmp_path / "config.openrouter.json").write_text("{}", encoding="utf-8")
    (tmp_path / "notes.json").write_text("{}", encoding="utf-8")
    seen = {}
    monkeypatch.setattr(pool_generate, "ClaudeBackend", lambda **kwargs: seen.setdefault("claude", kwargs))
    monkeypatch.setattr(pool_generate, "CodexBackend", lambda **kwargs: seen.setdefault("codex", kwargs))
    expected = (tmp_path.resolve() / "config.json", tmp_path.resolve() / "config.openrouter.json")
    pool_generate.make_backend("claude", tmp_path / "config.json", tmp_path, False)
    pool_generate.make_backend("codex", tmp_path / "config.json", tmp_path, False)
    assert seen["claude"]["max_turns"] == 7
    assert seen["claude"]["secret_files"] == seen["codex"]["secret_files"] == expected
    assert seen["claude"]["runtime_root"] == seen["codex"]["runtime_root"] == tmp_path


def test_claude_code_runs_in_a_config_dir_of_the_run_removed_once_no_query_runs(tmp_path, monkeypatch):
    settings = {
        "anthropic_base_url": "http://gateway",
        "anthropic_auth_token": "t",
        "model": "m",
        "effort": "high",
        "request_timeout": 60,
        "max_retries": 1,
        "max_turns": 7,
        "debug_llm_io": False,
        "runtime_root": tmp_path,
    }
    idle = ClaudeBackend(**settings)
    assert idle.config_dir.parent == tmp_path.resolve() and idle.config_dir.is_dir()
    idle.close()
    assert not idle.config_dir.exists()

    # A batch that is done closes the backend while a query still runs: the CLI keeps its config dir until that query ends.
    backend = ClaudeBackend(**settings)

    async def closed_while_running(spec, runtime):
        backend.close()
        assert backend.config_dir.is_dir()
        return {}, "s", {}

    monkeypatch.setattr(backend, "_run_query", closed_while_running)
    backend._turn(None, SimpleNamespace(conversation_id=None))
    assert not backend.config_dir.exists()
    with pytest.raises(RuntimeError, match="closed"):
        backend._turn(None, SimpleNamespace(conversation_id=None))


def test_a_codex_thread_turns_off_apps_and_image_generation(tmp_path):
    backend = SimpleNamespace(
        auth_mode="api_key",
        _sandbox_helper=tmp_path / "helper" / "codex-linux-sandbox",
        libreoffice_timeout=180,
        base_url="http://api",
        max_retries=1,
        stream_idle_timeout_ms=1000,
    )
    config = CodexBackend._thread_config(backend, network_enabled=True, libreoffice_broker_directory=tmp_path.resolve())
    assert (
        config["features"]["apps"]
        is config["features"]["image_generation"]
        is config["features"]["multi_agent"]
        is False
    )
    assert "agents" not in config  # openai-codex 0.144 rejects agents.enabled and fails the thread
    # API-key mode names its provider in the thread config, and leaves the sandbox to the permission profiles.
    assert config["model_provider"] in config["model_providers"]
    assert "sandbox_workspace_write" not in config


def test_the_sandbox_helper_is_found_where_old_and_new_codex_put_it(tmp_path):
    for layout in ("tmp/arg0/codex-arg0abc", "tmp/arg0-linux/codex-arg0xyz"):
        home = tmp_path / layout.split("/")[1]
        helper = home / layout / "codex-linux-sandbox"
        helper.parent.mkdir(parents=True)
        helper.write_text("#!/bin/sh\n")
        os.chmod(helper, 0o755)
        assert _find_sandbox_helper(home) == helper
