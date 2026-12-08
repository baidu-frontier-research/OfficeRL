"""Strict application configuration loaded from JSON."""

from __future__ import annotations

from pathlib import Path
from typing import Literal

from pydantic import Field, SecretStr

from .schema import NonEmptyText, StrictModel


class ClaudeProviderConfig(StrictModel):
    base_url: NonEmptyText
    auth_token: SecretStr
    model: NonEmptyText
    effort: NonEmptyText
    max_turns: int = Field(ge=1)
    request_timeout: int = Field(ge=1)
    max_retries: int = Field(ge=0)


class CodexApiKeyAuth(StrictModel):
    mode: Literal["api_key"]
    api_key: SecretStr
    base_url: NonEmptyText


class CodexChatGPTAuth(StrictModel):
    mode: Literal["chatgpt"]
    account_home: Path
    credential_store: Literal["auto", "file", "keyring"] = "auto"


class CodexProviderConfig(StrictModel):
    auth: CodexApiKeyAuth | CodexChatGPTAuth = Field(discriminator="mode")
    model: NonEmptyText
    reasoning_effort: NonEmptyText
    stream_idle_timeout_ms: int = Field(ge=1)
    max_retries: int = Field(ge=0)
    # CPUs the app-server subprocess may run on; null leaves it unconfined. Codex turns are I/O bound, so a small
    # fixed pool serves any batch width we run.
    app_server_cpus: int | None = Field(default=16, ge=1)


class AppConfig(StrictModel):
    claude: ClaudeProviderConfig
    codex: CodexProviderConfig


def load_config(path: Path) -> AppConfig:
    return AppConfig.model_validate_json(path.read_text(encoding="utf-8"))
