"""The Codex permission profiles a turn runs under, and the rule that admits only the managed preview commands."""

from __future__ import annotations

import json
from pathlib import Path

from .codex_auth import codex_auth_deny_paths

# Every Codex turn, in both auth modes, runs under one of these permission profiles.
READ_PROFILE = "taskgen_read_only"
WRITE_PROFILE = "taskgen_workspace"
NETWORK_PROFILE = "taskgen_workspace_network"
PERMISSION_PROFILES = (READ_PROFILE, WRITE_PROFILE, NETWORK_PROFILE)
_MANAGED_LIBREOFFICE_RULE = """\
prefix_rule(
    pattern = [
        ["libreoffice", "soffice"],
        "--headless",
        "--norestore",
        "--nofirststartwizard",
        "--convert-to",
        "pdf",
        "--outdir",
        ".",
    ],
    decision = "allow",
)
prefix_rule(
    pattern = ["pdftoppm", "-png", "-r", "144"],
    decision = "allow",
)
prefix_rule(
    pattern = [[
        "/bin/libreoffice",
        "/usr/bin/libreoffice",
        "/usr/lib/libreoffice/program/soffice",
        "/usr/lib/libreoffice/program/soffice.bin",
        "/bin/pdftoppm",
        "/usr/bin/pdftoppm",
    ]],
    decision = "forbidden",
    justification = "Use the managed logical libreoffice, soffice, or pdftoppm command from the prompt.",
)
"""


def permission_profile_overrides(account_home: Path, secret_files: tuple[Path, ...] = ()) -> tuple[str, ...]:
    """The app-server config overrides that define the profiles; every one denies the auth cache and the config files holding keys.

    A denied path that does not exist is harmless outside the writable roots, where all of these lie.
    """
    denied = (*codex_auth_deny_paths(account_home), *(str(path) for path in secret_files))
    filesystem = "{ " + ", ".join(f"{_toml_string(path)} = {_toml_string('deny')}" for path in denied) + " }"

    def profile(description: str, extends: str, network: bool = False) -> str:
        fields = [
            f"description = {_toml_string(description)}",
            f"extends = {_toml_string(extends)}",
            f"filesystem = {filesystem}",
        ]
        if network:
            fields.append('network = { enabled = true, domains = { "*" = "allow" } }')
        return "{ " + ", ".join(fields) + " }"

    return (
        f"default_permissions={_toml_string(READ_PROFILE)}",
        f"permissions.{READ_PROFILE}="
        + profile("taskgen.core read-only access with the auth cache and config files denied", ":read-only"),
        f"permissions.{WRITE_PROFILE}="
        + profile("taskgen.core workspace access with the auth cache and config files denied", ":workspace"),
        f"permissions.{NETWORK_PROFILE}="
        + profile(
            "taskgen.core networked workspace access with the auth cache and config files denied",
            ":workspace",
            network=True,
        ),
        "features.network_proxy=true",
    )


def install_managed_libreoffice_rule(codex_home: Path) -> None:
    """Write the exec-policy rule that lets the agent run the managed preview commands and nothing like them."""
    rules_dir = codex_home / "rules"
    if rules_dir.is_symlink():
        raise ValueError(f"Codex rules directory must not be a symlink: {rules_dir}")
    rules_dir.mkdir(mode=0o700, exist_ok=True)  # raises if a file stands there
    rules_dir.chmod(0o700)

    rule_path = rules_dir / "managed-libreoffice.rules"
    if rule_path.is_symlink() or (rule_path.exists() and not rule_path.is_file()):
        raise ValueError(f"Managed LibreOffice rule must be a regular file: {rule_path}")
    rule_path.write_text(_MANAGED_LIBREOFFICE_RULE, encoding="utf-8")
    rule_path.chmod(0o600)


def _toml_string(value: str) -> str:
    return json.dumps(value, ensure_ascii=True)
