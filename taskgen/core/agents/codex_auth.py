"""The dedicated ChatGPT login taskgen.core's Codex runs under, and the guards around its credential cache.

python -m taskgen.core.agents.codex_auth login|status|logout [--browser]
"""

from __future__ import annotations

import argparse
import fcntl
import os
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

import tomllib

from ..config import CodexChatGPTAuth, load_config

REPOSITORY_ROOT = Path(__file__).resolve().parents[3]
CODEX_SECRET_ENV_NAMES = ("OPENAI_API_KEY", "CODEX_API_KEY", "CODEX_ACCESS_TOKEN", "TASKGEN_CODEX_API_KEY")
#: An account config.toml must not redirect the provider or bring back the legacy sandbox settings.
_FORBIDDEN_ACCOUNT_CONFIG_KEYS = {
    "chatgpt_base_url",
    "model_provider",
    "model_providers",
    "openai_base_url",
    "profile",
    "profiles",
    "sandbox_mode",
    "sandbox_workspace_write",
}


class CodexAccountLock:
    """One exclusive lock per account home, so two processes never share a ChatGPT login."""

    def __init__(self, account_home: Path) -> None:
        self.path = account_home / ".taskgen.lock"
        self._handle: Any | None = None

    def acquire(self) -> None:
        try:
            descriptor = os.open(self.path, os.O_CREAT | os.O_RDWR | os.O_CLOEXEC | os.O_NOFOLLOW, 0o600)
        except OSError as exc:
            raise RuntimeError(f"Unable to open the ChatGPT account lock safely: {self.path}: {exc}") from None

        handle = os.fdopen(descriptor, "a+", encoding="utf-8")
        os.fchmod(handle.fileno(), 0o600)
        try:
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            handle.close()
            raise RuntimeError(
                f"The configured ChatGPT Codex account is already in use by another taskgen.core process: "
                f"{self.path.parent}"
            ) from None
        self._handle = handle

    def release(self) -> None:
        if self._handle is None:
            return
        handle, self._handle = self._handle, None
        try:
            fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
        finally:
            handle.close()

    def __enter__(self) -> CodexAccountLock:
        self.acquire()
        return self

    def __exit__(self, *exc_info: Any) -> None:
        self.release()


def prepare_codex_account_home(path: Path) -> Path:
    """Create the account home: persistent, outside the repository, ours, private, with no config that redirects it."""
    raw_path = Path(path).expanduser()
    if raw_path.is_symlink():
        raise ValueError(f"CODEX_ACCOUNT_HOME must not be a symbolic link: {raw_path}")

    account_home = raw_path.resolve()
    system_temp = Path(tempfile.gettempdir()).resolve()
    if account_home == system_temp or system_temp in account_home.parents:
        raise ValueError(
            f"CODEX_ACCOUNT_HOME must be persistent and outside the system temporary directory: {system_temp}"
        )
    if account_home == REPOSITORY_ROOT or REPOSITORY_ROOT in account_home.parents:
        raise ValueError(
            f"CODEX_ACCOUNT_HOME must be outside the repository so credentials cannot enter task workspaces or "
            f"result artifacts: {REPOSITORY_ROOT}"
        )

    account_home.mkdir(mode=0o700, parents=True, exist_ok=True)
    _require_current_user_owner(account_home, "CODEX_ACCOUNT_HOME")
    account_home.chmod(0o700)

    config_path = account_home / "config.toml"
    if config_path.exists():
        if config_path.is_symlink() or not config_path.is_file():
            raise ValueError(f"Codex account config must be a regular file: {config_path}")
        try:
            config = tomllib.loads(config_path.read_text(encoding="utf-8"))
        except (OSError, tomllib.TOMLDecodeError) as exc:
            raise ValueError(f"Invalid Codex account config {config_path}: {exc}") from None
        forbidden = sorted(_FORBIDDEN_ACCOUNT_CONFIG_KEYS.intersection(config))
        if forbidden:
            raise ValueError(
                "Dedicated ChatGPT CODEX_ACCOUNT_HOME must not override providers, base URLs, or legacy sandbox "
                "settings; remove: " + ", ".join(forbidden)
            )

    secure_codex_auth_file(account_home)
    return account_home


def secure_codex_auth_file(account_home: Path) -> None:
    """Reject a linked or foreign auth cache, and keep a file cache private."""
    auth_path = account_home / "auth.json"
    if not auth_path.exists() and not auth_path.is_symlink():
        return
    if auth_path.is_symlink() or not auth_path.is_file():
        raise RuntimeError(f"Codex auth cache must be a regular file: {auth_path}")
    _require_current_user_owner(auth_path, "Codex auth cache")
    auth_path.chmod(0o600)


def codex_account_environment(account_home: Path) -> dict[str, str]:
    """The app-server's environment: its home, and every API-key variable blanked so none can stand in for the login."""
    return {"CODEX_HOME": str(account_home), **{name: "" for name in CODEX_SECRET_ENV_NAMES}}


def codex_account_config_overrides(credential_store: str) -> tuple[str, ...]:
    """Pin the account runtime to ChatGPT auth and the built-in OpenAI provider."""
    return (
        f'cli_auth_credentials_store="{credential_store}"',
        'forced_login_method="chatgpt"',
        'model_provider="openai"',
    )


def codex_auth_deny_paths(account_home: Path) -> tuple[str, ...]:
    """The credential cache's paths, denied to model-generated commands."""
    return (str(account_home / "auth.json"), str(account_home / "auth.json.*"), str(account_home / ".auth.json*"))


def read_codex_account(codex: Any) -> str | None:
    """Check the app-server is signed in to a ChatGPT account, and return its plan."""
    try:
        response = codex.account(refresh_token=True)
    except Exception as exc:
        raise RuntimeError(f"Unable to read the Codex account: {exc}") from None

    account = getattr(response, "account", None)
    root = getattr(account, "root", account)
    if root is None:
        raise RuntimeError(
            "No ChatGPT Codex login is available in CODEX_ACCOUNT_HOME; run `python -m taskgen.core.agents.codex_auth login` first"
        )

    auth_type = getattr(root, "type", None)
    auth_type = None if auth_type is None else str(getattr(auth_type, "value", auth_type))
    if auth_type != "chatgpt":
        raise RuntimeError(
            f"CODEX_AUTH_MODE=chatgpt requires a ChatGPT login, but the cached account type is {auth_type or 'unknown'}"
        )

    plan = getattr(root, "plan_type", None)
    return None if plan is None else str(getattr(plan, "value", plan))


def load_codex_sdk() -> Any:
    try:
        import openai_codex as sdk
    except ModuleNotFoundError as exc:
        raise RuntimeError("taskgen.core Codex requires openai-codex") from exc
    return sdk


def _require_current_user_owner(path: Path, label: str) -> None:
    owner, current = path.stat().st_uid, os.geteuid()
    if owner != current:
        raise PermissionError(
            f"{label} must be owned by the current user: path={path}, owner={owner}, current={current}"
        )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Manage the dedicated ChatGPT login used by taskgen.core Codex.")
    parser.add_argument("command", choices=("login", "status", "logout"))
    parser.add_argument("--config", type=Path, default=Path(__file__).resolve().parents[1] / "config.json")
    parser.add_argument("--account-home", type=Path)
    parser.add_argument("--credential-store", choices=("auto", "file", "keyring"))
    parser.add_argument(
        "--browser", action="store_true", help="Use browser callback login instead of the default device-code flow."
    )
    args = parser.parse_args()

    try:
        if args.browser and args.command != "login":
            raise ValueError("--browser is valid only with the login command")

        auth = load_config(args.config.expanduser().resolve()).codex.auth
        if not isinstance(auth, CodexChatGPTAuth):
            raise ValueError("Codex account commands require codex.auth.mode=chatgpt")

        account_home = prepare_codex_account_home(args.account_home or auth.account_home)
        overrides = codex_account_config_overrides(args.credential_store or auth.credential_store)
        sdk = load_codex_sdk()
        with (
            CodexAccountLock(account_home),
            sdk.Codex(
                config=sdk.CodexConfig(
                    config_overrides=overrides, cwd=str(account_home), env=codex_account_environment(account_home)
                )
            ) as codex,
        ):
            if args.command == "status":
                plan = read_codex_account(codex)
                secure_codex_auth_file(account_home)
                print(f"Codex account: type=chatgpt, plan={plan or 'unknown'}")
            elif args.command == "logout":
                codex.logout()
                secure_codex_auth_file(account_home)
                print("Signed out the dedicated taskgen.core Codex account")
            else:
                try:
                    plan = read_codex_account(codex)
                except RuntimeError as exc:
                    if not str(exc).startswith("No ChatGPT Codex login"):
                        raise

                    handle = codex.login_chatgpt() if args.browser else codex.login_chatgpt_device_code()
                    if args.browser:
                        print(f"Open this URL to sign in: {handle.auth_url}")
                    else:
                        print(f"Open this URL: {handle.verification_url}")
                        print(f"Enter this one-time code: {handle.user_code}")

                    try:
                        completed = handle.wait()
                    except KeyboardInterrupt:
                        handle.cancel()
                        raise
                    if not getattr(completed, "success", False):
                        raise RuntimeError(
                            f"ChatGPT Codex login failed: "
                            f"{getattr(completed, 'error', None) or 'unknown login failure'}"
                        ) from None

                    for attempt in range(5):
                        try:
                            plan = read_codex_account(codex)
                            break
                        except RuntimeError:
                            if attempt == 4:
                                raise
                            time.sleep(3)
                    secure_codex_auth_file(account_home)
                    print(f"Signed in: type=chatgpt, plan={plan or 'unknown'}")
                else:
                    print(f"Already signed in: type=chatgpt, plan={plan or 'unknown'}")
    except KeyboardInterrupt:
        print("Codex account command cancelled", file=sys.stderr)
        sys.exit(130)
    except (FileNotFoundError, PermissionError, RuntimeError, ValueError) as exc:
        print(f"Codex account command failed: {exc}", file=sys.stderr)
        sys.exit(2)
