"""Which tools a Claude turn may use and on which paths, and the sandbox its shell commands run in."""

from __future__ import annotations

import shlex
from pathlib import Path
from typing import Any

from ..preview.commands import LIBREOFFICE_SANDBOX_EXCLUDED_COMMANDS, MANAGED_PREVIEW_DIRECT_EXECUTABLES
from .base import path_within
from .codex_auth import CODEX_SECRET_ENV_NAMES

STRUCTURED_OUTPUT_TOOL = "StructuredOutput"
#: Taken out of every sandboxed command's environment. The CLI keeps them for its own API calls.
SECRET_ENV_NAMES = ("ANTHROPIC_AUTH_TOKEN", "ANTHROPIC_API_KEY", *CODEX_SECRET_ENV_NAMES)
#: The preview executables by absolute path; only the managed logical names may run them.
DIRECT_PREVIEW_DENY_RULES = [
    rule
    for executable in MANAGED_PREVIEW_DIRECT_EXECUTABLES
    for rule in (f"Bash({executable})", f"Bash({executable}:*)")
]
_BLOCKED_EXECUTABLES = {
    "chroot",
    "doas",
    "docker",
    "kubectl",
    "mount",
    "nsenter",
    "podman",
    "su",
    "sudo",
    "umount",
    "unshare",
}
_COMMAND_SEPARATORS = {"\n", "&", "&&", "(", ")", ";", "|", "|&", "||", "`"}
_COMMAND_WRAPPERS = {"command", "env", "exec", "nohup"}


def claude_code_sandbox_settings(
    write_workspace: Path, *, network_access: bool, deny_read: tuple[Path, ...] = ()
) -> dict[str, Any]:
    """Claude Code's sandbox for one turn. Sandboxed commands read most of the machine by default,
    so the files holding keys are denied by path, and the key variables are taken out of their
    environment. The file tools are held to the task by agent_pre_tool_hook instead.

    The managed preview commands run outside the sandbox (excludedCommands); the hook admits
    them only in their one fixed form, and they reach only the preview broker.
    """
    return {
        "enabled": True,
        "failIfUnavailable": True,
        "autoAllowBashIfSandboxed": False,
        "allowUnsandboxedCommands": False,
        "excludedCommands": list(LIBREOFFICE_SANDBOX_EXCLUDED_COMMANDS),
        "enableWeakerNestedSandbox": True,
        "network": {
            "allowedDomains": ["*"] if network_access else [],
            "allowAllUnixSockets": False,
            "allowLocalBinding": False,
        },
        "filesystem": {"denyRead": [str(path) for path in deny_read], "allowWrite": [str(write_workspace.resolve())]},
        "credentials": {"envVars": [{"name": name, "mode": "deny"} for name in SECRET_ENV_NAMES]},
    }


def agent_pre_tool_hook(*, workspace: Path, read_roots: tuple[Path, ...], network_access: bool) -> Any:
    """The PreToolUse hook that denies every tool call validate_agent_tool refuses."""

    async def validate_tool(hook_input: dict[str, Any], _tool_use_id: str | None, _context: Any) -> dict[str, Any]:
        error = validate_agent_tool(
            str(hook_input.get("tool_name", "")),
            hook_input.get("tool_input", {}),
            workspace=workspace,
            read_roots=read_roots,
            network_access=network_access,
        )
        if error is None:
            return {}
        return {
            "hookSpecificOutput": {
                "hookEventName": "PreToolUse",
                "permissionDecision": "deny",
                "permissionDecisionReason": error,
            }
        }

    return validate_tool


def validate_agent_tool(
    tool_name: str, input_data: Any, *, workspace: Path, read_roots: tuple[Path, ...], network_access: bool
) -> str | None:
    """Why a tool call is refused, or None. File tools stay in the turn's roots, and write only the workspace; Bash runs no
    escalation, no recursive rm, and the preview executables only as the managed commands."""
    if not isinstance(input_data, dict):
        return f"Invalid input for tool: {tool_name}"
    if tool_name == STRUCTURED_OUTPUT_TOOL:
        return None

    if tool_name in {"Read", "Glob", "Grep", "Write", "Edit"}:
        path_value = str(input_data.get("file_path") or input_data.get("path") or input_data.get("pattern") or "")
        if not path_value:
            return f"{tool_name} requires a task path"
        allowed_roots = (workspace,) if tool_name in {"Write", "Edit"} else read_roots
        if not _is_agent_path(path_value, workspace, allowed_roots):
            return f"{tool_name} outside the allowed task roots is not permitted"
        return None

    if tool_name == "Bash":
        return _validate_agent_command(str(input_data.get("command", "")).strip())
    if tool_name in {"WebFetch", "WebSearch"}:
        return None if network_access else "Network tools are disabled for this Agent turn"
    return f"Tool is not allowed: {tool_name}"


def _is_agent_path(path_value: str, workspace: Path, allowed_roots: tuple[Path, ...]) -> bool:
    if ".." in Path(path_value).parts:
        return False
    try:
        path = Path(path_value).expanduser()
        resolved = path.resolve() if path.is_absolute() else (workspace / path).resolve()
    except OSError:
        return False
    return any(path_within(resolved, root) for root in allowed_roots)


def _validate_agent_command(command: str) -> str | None:
    if not command:
        return "Empty shell command is not allowed"

    try:
        lexer = shlex.shlex(command, posix=True, punctuation_chars=";&|<>()`\n")
        lexer.whitespace = " \t\r"
        lexer.whitespace_split = True
        lexer.commenters = ""
        parts = list(lexer)
    except ValueError:
        return "Could not parse shell command"
    if not parts:
        return "Empty shell command is not allowed"

    command_positions = _shell_command_positions(parts)
    has_libreoffice = any(Path(token).name in {"libreoffice", "soffice"} for token in parts)
    has_pdftoppm = any(Path(token).name == "pdftoppm" for token in parts)

    if has_libreoffice and has_pdftoppm:
        return "Managed LibreOffice and pdftoppm must use separate Bash calls"
    if has_libreoffice:
        error = _validate_managed_libreoffice_command(parts, command_positions)
        if error is not None:
            return error
    elif has_pdftoppm:
        error = _validate_managed_pdftoppm_command(parts, command_positions)
        if error is not None:
            return error

    for index, executable in command_positions:
        if executable in _BLOCKED_EXECUTABLES:
            return f"Blocked Agent command: {executable}"
        if executable == "rm" and _uses_recursive_rm(parts, index):
            return "Recursive rm is blocked inside task workspaces"
    return None


def _validate_managed_libreoffice_command(parts: list[str], command_positions: list[tuple[int, str]]) -> str | None:
    if len(command_positions) != 1 or command_positions[0][0] != 0:
        return "Managed LibreOffice must be a standalone top-level command"
    if (
        parts[0] not in {"libreoffice", "soffice"}
        or len(parts) != 9
        or parts[1:7] != ["--headless", "--norestore", "--nofirststartwizard", "--convert-to", "pdf", "--outdir"]
    ):
        return "Only the fixed managed LibreOffice command is allowed"
    office_name = parts[8]
    if (
        parts[7] != "."
        or Path(office_name).name != office_name
        or Path(office_name).suffix.lower() not in {".docx", ".xlsx", ".pptx"}
    ):
        return "Managed LibreOffice requires the assigned logical Office file name"
    return None


def _validate_managed_pdftoppm_command(parts: list[str], command_positions: list[tuple[int, str]]) -> str | None:
    if len(command_positions) != 1 or command_positions[0][0] != 0:
        return "Managed pdftoppm must be a standalone top-level command"
    if len(parts) != 6 or parts[:4] != ["pdftoppm", "-png", "-r", "144"]:
        return "Only the fixed managed pdftoppm command is allowed"
    pdf_name = parts[4]
    if Path(pdf_name).name != pdf_name or Path(pdf_name).suffix.lower() != ".pdf" or parts[5] != "page":
        return "Managed pdftoppm requires the assigned logical PDF and page names"
    return None


def _shell_command_positions(parts: list[str]) -> list[tuple[int, str]]:
    """Each token that sits where the shell expects a command, with its executable's name."""
    commands, expect_command = [], True
    for index, token in enumerate(parts):
        if token in _COMMAND_SEPARATORS:
            expect_command = True
            continue
        name, separator, _ = token.partition("=")
        if (
            not expect_command
            or token.startswith(("<", ">"))
            or (separator and name.isidentifier())
            or token in {"!", "time"}
            or token.startswith("-")
        ):
            continue
        executable = Path(token).name
        commands.append((index, executable))
        expect_command = executable in _COMMAND_WRAPPERS
    return commands


def _uses_recursive_rm(parts: list[str], command_index: int) -> bool:
    for argument in parts[command_index + 1 :]:
        if argument in _COMMAND_SEPARATORS:
            break
        if argument in {"-r", "-R", "--recursive"} or (
            argument.startswith("-") and not argument.startswith("--") and "r" in argument[1:].lower()
        ):
            return True
    return False
