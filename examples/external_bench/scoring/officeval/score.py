"""Score an external_bench OfficeVal run with OmegaUse-OfficeVal's own verifiers.

    ./score.sh <run_dir>               # full 100-task scoring: Linux non-COM + dockurr/windows COM
    ./score.sh <run_dir> --rescore-com # keep Linux results under score/, re-run COM verifiers in winvm
    ./score.sh <run_dir> --skip-com    # Linux-only: explicitly skip COM-required verifiers

The official CLI takes one ZIP holding ``officeval_001/`` .. ``officeval_100/``, validates it, asks for
confirmation on the terminal, and runs each verifier in a subprocess of its own. This driver builds
that submission tree from the episodes, one per rollout slot, and calls the pieces the CLI's batch
runner calls, from the checkout and unchanged; only the terminal prompt is left out:

* ``core.document_validator.validate_documents``: a directory that is empty or holds no supported
  document, and a missing one, take the runner's dimension-one failure
  (``core.batch_runner._build_dim1_format_failure_result``) without entering the verifier.
* Non-COM verifiers run in parallel on Linux via ``core.worker.run_verifier(..., com_enabled=False)``.
* COM-required verifiers (``core.config.COM_REQUIRED_VERIFIER_IDS``) run sequentially inside a local
  ``dockurr/windows`` (``winvm``) container via ``run_win_com.py`` (``com_enabled=True``), triggered
  over SSH with ``schtasks /create ... /it`` + ``schtasks /run`` so desktop Office COM runs in the
  container's autologon interactive desktop session. Configure ``winvm`` via CLI flags,
  ``OFFICEVAL_WINVM_*`` environment variables, or ``winvm.env`` next to ``score.sh``. Passing
  ``--skip-com`` (or ``--com-mode skip``) explicitly opts out of ``winvm`` and marks those verifiers
  ``skipped`` instead of silently omitting them.

The tree is ``score/submissions/r<slot>/officeval_<NNN>/``, holding the files the episode handed back
at their paths under ``/workspace`` -- what the official runner archives -- each with the
modification time the agent left it, since a verifier picks the newest of several candidates.

Completion is the official one (``docs/result-format.md``): 0 when dimension one fails, otherwise
``max(0, total_score) / max_score``. A task with no episode in a slot, an error and a timeout all
score 0 and are counted. Two denominators, both reported: ``scorable``, the verifiers not marked
``skipped`` (all 100 when scored with ``winvm``), and ``all``, every verifier, a skipped one scoring 0.

Beside the score, what no work earns: the task inputs, untouched, are submitted the same way
(``score/submissions/inputs/``), and the tasks they already score on are listed under ``sanity``.
The runner never submits an untouched input, but an agent that re-saves one unchanged does.
"""

from __future__ import annotations

import argparse
import collections
import concurrent.futures
import dataclasses
import datetime
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

try:
    from tqdm import tqdm
except ModuleNotFoundError:  # pragma: no cover -- allows importing score.py outside bench-officeval
    class tqdm:  # type: ignore[no-redef]
        def __init__(self, iterable=None, **_kwargs):
            self._iterable = iterable

        def __iter__(self):
            return iter(self._iterable or ())

        def __enter__(self):
            return self

        def __exit__(self, *_exc):
            return False

        def update(self, _n=1):
            pass

#: The checkout pinned as a submodule.
OFFICEVAL = Path(__file__).resolve().parents[4] / "third_party/OmegaUse-OfficeVal"
HERE = Path(__file__).resolve().parent
WORKSPACE = "workspace"
#: Programs a verifier uses when it finds them and does without otherwise; which were there is reported.
OPTIONAL_TOOLS = ("ffmpeg", "ffprobe", "tesseract")
#: Error substrings that typically indicate an expired O365 Grace license or non-interactive COM failure.
_COM_INFRA_HINTS = ("0xC004F009", "-2146823197", "pywintypes.com_error", "Documents.Open", "SaveAs2")


@dataclasses.dataclass(frozen=True)
class WinVMConfig:
    shared: Path | None
    ssh_key: Path | None
    host: str = "127.0.0.1"
    port: int = 2222
    user: str = "agent"
    share_unc: str = r"\\host.lan\Data"
    python: str = r"C:\Program Files\Python312\python.exe"
    poll_seconds: float = 2.0
    keep_job: bool = False


def _load_officeval(officeval_root: Path) -> tuple[Any, Any, Any, Any, Any, Any]:
    root = officeval_root.resolve()
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    from core import config as cfg  # noqa: PLC0415 -- the official modules, unmodified
    from core.batch_runner import _build_dim1_format_failure_result  # noqa: PLC0415
    from core.document_validator import validate_documents  # noqa: PLC0415
    from core.result_store import build_system_result  # noqa: PLC0415
    from core.verifier_registry import build_registry  # noqa: PLC0415
    from core.worker import run_verifier  # noqa: PLC0415

    return (
        cfg,
        _build_dim1_format_failure_result,
        validate_documents,
        build_system_result,
        build_registry,
        run_verifier,
    )


def _env_path(name: str) -> Path | None:
    raw = os.environ.get(name, "").strip()
    return Path(raw) if raw else None


def _ps_quote(value: str) -> str:
    """Single-quote a literal string for Windows PowerShell 5.1."""
    return "'" + value.replace("'", "''") + "'"


def _ssh_args(winvm: WinVMConfig, remote_command: str) -> list[str]:
    cmd = [
        "ssh",
        "-o",
        "BatchMode=yes",
        "-o",
        "StrictHostKeyChecking=accept-new",
        "-o",
        "ConnectTimeout=15",
        "-p",
        str(winvm.port),
    ]
    if winvm.ssh_key is not None:
        cmd.extend(["-i", str(winvm.ssh_key)])
    cmd.extend([f"{winvm.user}@{winvm.host}", remote_command])
    return cmd


def _run_ssh(winvm: WinVMConfig, remote_command: str, timeout: int = 30) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        _ssh_args(winvm, remote_command),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )


def _preflight_winvm(winvm: WinVMConfig) -> None:
    """Verify host shared dir, SSH reachability, VM Python, and SMB mount before running verifiers."""
    if winvm.shared is None:
        raise SystemExit(
            "OfficeVal COM scoring runs via dockurr/windows (winvm) by default to match the paper's "
            "100-task evaluation.\n"
            "Set --winvm-shared / OFFICEVAL_WINVM_SHARED (or copy "
            f"{HERE / 'winvm.env.example'} to {HERE / 'winvm.env'}), "
            "or pass --skip-com to explicitly skip COM verifiers on Linux."
        )
    if not winvm.shared.is_dir():
        raise SystemExit(f"--winvm-shared directory does not exist: {winvm.shared}")
    if winvm.ssh_key is not None and not winvm.ssh_key.is_file():
        raise SystemExit(f"--winvm-ssh-key file does not exist: {winvm.ssh_key}")
    if any(ch in winvm.share_unc for ch in ('"', "\r", "\n", " ", "\t")):
        raise SystemExit(f"--winvm-share-unc must not contain whitespace or quotes: {winvm.share_unc!r}")

    probe_name = f".officeval_probe_{os.getpid()}_{time.time_ns()}"
    probe_host = winvm.shared / probe_name
    probe_unc = winvm.share_unc.rstrip("\\") + "\\" + probe_name
    probe_host.write_text("ok\n", encoding="utf-8")
    try:
        ps = (
            f"if (-not (Test-Path -LiteralPath {_ps_quote(winvm.python)})) {{ exit 11 }}; "
            f"if (-not (Test-Path -LiteralPath {_ps_quote(probe_unc)})) {{ exit 12 }}; "
            "exit 0"
        )
        try:
            proc = _run_ssh(winvm, ps, timeout=30)
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise SystemExit(
                f"Failed to connect to winvm ({winvm.user}@{winvm.host}:{winvm.port}) over SSH: {exc}\n"
                "Check that the dockurr/windows container is running and SSH settings are right, "
                "or pass --skip-com for Linux-only scoring."
            ) from exc
    finally:
        try:
            probe_host.unlink(missing_ok=True)
        except OSError:
            pass

    if proc.returncode == 11:
        raise SystemExit(
            f"Python executable not found inside winvm: {winvm.python}\n"
            "Set --winvm-python / OFFICEVAL_WINVM_PYTHON to the Windows Python path with pywin32 installed."
        )
    if proc.returncode == 12:
        raise SystemExit(
            f"Host directory {winvm.shared} was not visible inside winvm at {winvm.share_unc}.\n"
            "Check --winvm-shared and --winvm-share-unc (dockurr/windows mounts the shared folder at \\\\host.lan\\Data)."
        )
    if proc.returncode != 0:
        detail = (proc.stderr or proc.stdout).strip()
        raise SystemExit(
            f"winvm SSH preflight failed (exit {proc.returncode}) for {winvm.user}@{winvm.host}:{winvm.port}: {detail}\n"
            "Check that the dockurr/windows container is running and --winvm-ssh-key is authorized, "
            "or pass --skip-com for Linux-only scoring."
        )


def _tail_text(path: Path, max_lines: int = 40) -> str:
    if not path.is_file():
        return "(no win_eval.log written)"
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    return "\n".join(lines[-max_lines:])


def _query_scheduled_task(winvm: WinVMConfig, task_name: str) -> tuple[str, int | None] | None:
    ps = (
        f"$t = Get-ScheduledTask -TaskName {_ps_quote(task_name)} -ErrorAction SilentlyContinue; "
        f"if ($t) {{ $i = Get-ScheduledTaskInfo -TaskName {_ps_quote(task_name)}; "
        'Write-Output "$($t.State)|$($i.LastTaskResult)" }'
    )
    try:
        proc = _run_ssh(winvm, ps, timeout=20)
    except (OSError, subprocess.TimeoutExpired):
        return None
    if proc.returncode != 0:
        return None
    for line in proc.stdout.splitlines():
        if "|" in line:
            state, raw_rc = line.strip().split("|", 1)
            try:
                return state.strip(), int(raw_rc.strip())
            except ValueError:
                return state.strip(), None
    return None


def _run_winvm_com(
    winvm: WinVMConfig,
    officeval_root: Path,
    cfg: Any,
    submissions_root: Path,
    slot_keys: list[int | str],
    com_ids: list[str],
    timeout_seconds: int,
) -> dict[tuple[int | str, str], dict]:
    """Stage COM tasks on the winvm SMB share, run them via schtasks /it, and collect results."""
    assert winvm.shared is not None
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    suffix = f"{stamp}_{os.getpid()}"
    job_name = f"ovcom_{suffix}"
    task_name = f"officeval_com_{suffix}"
    job_dir = winvm.shared / job_name
    unc_job = winvm.share_unc.rstrip("\\") + "\\" + job_name

    slot_pairs = [(slot, "inputs" if slot == "inputs" else f"r{slot}") for slot in slot_keys]
    ignore_pycache = shutil.ignore_patterns("__pycache__", "*.pyc", "*.pyo")

    job_dir.mkdir(parents=True, exist_ok=False)
    shutil.copy2(HERE / "run_win_com.py", job_dir / "run_win_com.py")
    shutil.copytree(officeval_root / "core", job_dir / "code" / "core", ignore=ignore_pycache)
    shutil.copytree(officeval_root / "verifiers", job_dir / "code" / "verifiers", ignore=ignore_pycache)

    for _, slot_name in slot_pairs:
        (job_dir / "submissions" / slot_name).mkdir(parents=True, exist_ok=True)
        # Pre-create result dirs on Linux because mkdir on \\host.lan\Data can fail silently in Windows.
        (job_dir / "results" / slot_name).mkdir(parents=True, exist_ok=True)
        for id_ in com_ids:
            src_dir = submissions_root / slot_name / cfg.dir_name(id_)
            if src_dir.is_dir():
                shutil.copytree(
                    src_dir,
                    job_dir / "submissions" / slot_name / cfg.dir_name(id_),
                    copy_function=shutil.copy2,
                )

    ids_csv = ",".join(com_ids)
    run_cmd = (
        "@echo off\r\n"
        "setlocal\r\n"
        "set PYTHONUTF8=1\r\n"
        "set PYTHONIOENCODING=utf-8\r\n"
        f'"{winvm.python}" "{unc_job}\\run_win_com.py"'
        f' --officeval "{unc_job}\\code"'
        f' --submissions-root "{unc_job}\\submissions"'
        f' --out-root "{unc_job}\\results"'
        f" --ids {ids_csv}"
        f" --timeout {timeout_seconds}"
        f' > "{unc_job}\\win_eval.log" 2>&1\r\n'
        "set RC=%ERRORLEVEL%\r\n"
        f'echo %RC% > "{unc_job}\\done.tmp"\r\n'
        f'move /y "{unc_job}\\done.tmp" "{unc_job}\\done.txt" >nul 2>&1\r\n'
        f'if not exist "{unc_job}\\done.txt" echo %RC% > "{unc_job}\\done.txt"\r\n'
        "exit /b %RC%\r\n"
    )
    mk_task_cmd = (
        "@echo off\r\n"
        f"schtasks /delete /tn {task_name} /f >nul 2>&1\r\n"
        f'schtasks /create /tn {task_name} /tr "cmd /c {unc_job}\\run.cmd" /sc once /st 00:00 /it /f\r\n'
        "if errorlevel 1 exit /b %errorlevel%\r\n"
        f"schtasks /run /tn {task_name}\r\n"
    )
    (job_dir / "run.cmd").write_bytes(run_cmd.encode("ascii"))
    (job_dir / "mk_task.cmd").write_bytes(mk_task_cmd.encode("ascii"))

    expected = [(slot, slot_name, id_) for slot, slot_name in slot_pairs for id_ in com_ids]
    done_file = job_dir / "done.txt"
    log_file = job_dir / "win_eval.log"
    succeeded = False

    try:
        trigger = _run_ssh(winvm, f"cmd.exe /c {_ps_quote(unc_job + chr(92) + 'mk_task.cmd')}", timeout=60)
        if trigger.returncode != 0:
            raise RuntimeError(
                f"Failed to launch winvm scheduled task {task_name} (exit {trigger.returncode}):\n"
                f"stdout: {trigger.stdout.strip()}\nstderr: {trigger.stderr.strip()}"
            )

        started_at = time.monotonic()
        deadline = started_at + max(300.0, len(expected) * (timeout_seconds + 30.0) + 300.0)
        last_state_check = started_at
        seen: set[tuple[str, str]] = set()

        with tqdm(total=len(expected), desc="winvm COM", unit="task", disable=None) as bar:
            while True:
                newly_done = 0
                for _, slot_name, id_ in expected:
                    key = (slot_name, id_)
                    if key not in seen and (job_dir / "results" / slot_name / f"{id_}.json").is_file():
                        seen.add(key)
                        newly_done += 1
                if newly_done:
                    bar.update(newly_done)

                if done_file.is_file():
                    break

                now = time.monotonic()
                if now >= deadline:
                    raise RuntimeError(
                        f"Timed out waiting for winvm COM job {job_name} ({len(seen)}/{len(expected)} finished).\n"
                        f"win_eval.log tail:\n{_tail_text(log_file)}"
                    )

                if now - started_at >= 10.0 and now - last_state_check >= 15.0:
                    last_state_check = now
                    status = _query_scheduled_task(winvm, task_name)
                    if status is not None and status[0] != "Running":
                        time.sleep(3.0)
                        if done_file.is_file():
                            break
                        state, last_rc = status
                        raise RuntimeError(
                            f"winvm scheduled task {task_name} is {state!r} (LastTaskResult={last_rc}) "
                            f"without writing done.txt ({len(seen)}/{len(expected)} finished). "
                            "Ensure the winvm autologon desktop session is active (required for schtasks /it).\n"
                            f"win_eval.log tail:\n{_tail_text(log_file)}"
                        )

                time.sleep(winvm.poll_seconds)

            # Final sweep so progress bar reaches total when done.txt arrives right after the last file.
            for _, slot_name, id_ in expected:
                key = (slot_name, id_)
                if key not in seen and (job_dir / "results" / slot_name / f"{id_}.json").is_file():
                    seen.add(key)
                    bar.update(1)

        raw_rc = done_file.read_text(encoding="utf-8", errors="replace").strip()
        try:
            rc = int(raw_rc.splitlines()[0].strip())
        except (IndexError, ValueError) as exc:
            raise RuntimeError(
                f"Malformed done.txt in {job_dir}: {raw_rc!r}\nwin_eval.log tail:\n{_tail_text(log_file)}"
            ) from exc
        if rc != 0:
            raise RuntimeError(
                f"winvm COM runner exited with code {rc}.\nwin_eval.log tail:\n{_tail_text(log_file)}"
            )

        results: dict[tuple[int | str, str], dict] = {}
        missing: list[str] = []
        com_infra_errors: list[str] = []
        for slot, slot_name, id_ in expected:
            result_path = job_dir / "results" / slot_name / f"{id_}.json"
            if not result_path.is_file():
                missing.append(f"{slot_name}/{id_}.json")
                continue
            result = json.loads(result_path.read_text(encoding="utf-8"))
            results[(slot, id_)] = result
            err = str(result.get("error") or "")
            if result.get("status") == "error" and any(hint in err for hint in _COM_INFRA_HINTS):
                com_infra_errors.append(f"{slot_name}/{id_}: {err[:120]}")

        if missing:
            raise RuntimeError(
                f"winvm COM job finished but {len(missing)} result files are missing: {missing[:10]}\n"
                f"win_eval.log tail:\n{_tail_text(log_file)}"
            )

        if com_infra_errors:
            print(
                "[officeval] WARNING: detected possible Office COM / license errors in winvm results:\n  "
                + "\n  ".join(com_infra_errors[:5])
                + "\n  If O365 Grace expired (0xC004F009), run `cscript \"C:\\Program Files\\Microsoft Office\\"
                "Office16\\OSPP.VBS\" /rearm` inside winvm, then re-run with --rescore-com.",
                file=sys.stderr,
            )

        succeeded = True
        return results
    finally:
        try:
            _run_ssh(winvm, f"schtasks /delete /tn {task_name} /f 2>$null; exit 0", timeout=15)
        except Exception:  # noqa: BLE001
            pass
        if succeeded and not winvm.keep_job:
            shutil.rmtree(job_dir, ignore_errors=True)
        elif not succeeded:
            print(f"[officeval] Keeping winvm job directory for debugging: {job_dir}", file=sys.stderr)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("run_dir", type=Path)
    parser.add_argument(
        "--officeval",
        type=Path,
        default=_env_path("OFFICEVAL_ROOT") or OFFICEVAL,
        help="path to the OmegaUse-OfficeVal checkout (default: third_party/OmegaUse-OfficeVal)",
    )
    parser.add_argument("--workers", type=int, default=8, help="non-COM verifier subprocesses run at once on Linux")
    parser.add_argument(
        "--timeout-seconds",
        type=int,
        default=None,
        help="per-verifier timeout in seconds (default: checkout's DEFAULT_TASK_TIMEOUT_SECONDS)",
    )
    parser.add_argument(
        "--dataset",
        type=Path,
        default=None,
        help="the dataset snapshot the pool was built from; default: what the episodes recorded",
    )
    parser.add_argument(
        "--com-mode",
        choices=("winvm", "skip"),
        default="winvm",
        help="how to handle COM-required verifiers (default: winvm, matching the paper's 100-task scoring)",
    )
    parser.add_argument(
        "--skip-com",
        action="store_true",
        help="shorthand for --com-mode skip (explicitly skip COM verifiers on Linux without winvm)",
    )
    parser.add_argument(
        "--rescore-com",
        action="store_true",
        help="keep existing non-COM results under score/, re-run only COM verifiers in winvm, and rebuild summary",
    )
    parser.add_argument(
        "--winvm-shared",
        type=Path,
        default=_env_path("OFFICEVAL_WINVM_SHARED"),
        help="host directory mounted into dockurr/windows as \\\\host.lan\\Data (env: OFFICEVAL_WINVM_SHARED)",
    )
    parser.add_argument(
        "--winvm-ssh-key",
        type=Path,
        default=_env_path("OFFICEVAL_WINVM_SSH_KEY"),
        help="SSH private key for winvm (env: OFFICEVAL_WINVM_SSH_KEY)",
    )
    parser.add_argument(
        "--winvm-host",
        default=os.environ.get("OFFICEVAL_WINVM_HOST", "127.0.0.1"),
        help="winvm SSH host (default: 127.0.0.1, env: OFFICEVAL_WINVM_HOST)",
    )
    parser.add_argument(
        "--winvm-port",
        type=int,
        default=int(os.environ.get("OFFICEVAL_WINVM_PORT", "2222")),
        help="winvm SSH port (default: 2222, env: OFFICEVAL_WINVM_PORT)",
    )
    parser.add_argument(
        "--winvm-user",
        default=os.environ.get("OFFICEVAL_WINVM_USER", "agent"),
        help="winvm SSH user (default: agent, env: OFFICEVAL_WINVM_USER)",
    )
    parser.add_argument(
        "--winvm-share-unc",
        default=os.environ.get("OFFICEVAL_WINVM_SHARE_UNC", r"\\host.lan\Data"),
        help=r"SMB UNC path inside winvm matching --winvm-shared (default: \\host.lan\Data)",
    )
    parser.add_argument(
        "--winvm-python",
        default=os.environ.get("OFFICEVAL_WINVM_PYTHON", r"C:\Program Files\Python312\python.exe"),
        help=r"Python executable inside winvm with pywin32 installed (default: C:\Program Files\Python312\python.exe)",
    )
    parser.add_argument(
        "--winvm-poll-seconds",
        type=float,
        default=2.0,
        help="seconds between polling done.txt on --winvm-shared (default: 2.0)",
    )
    parser.add_argument(
        "--keep-winvm-job",
        action="store_true",
        help="keep the staged job directory under --winvm-shared after a successful winvm run",
    )
    return parser


def main(argv: list[str] | None = None) -> None:
    parser = _build_parser()
    args = parser.parse_args(argv)
    com_mode = "skip" if args.skip_com else args.com_mode
    if args.rescore_com and com_mode != "winvm":
        parser.error("--rescore-com requires --com-mode winvm (cannot be combined with --skip-com)")

    officeval_root = args.officeval.resolve()
    (
        cfg,
        _build_dim1_format_failure_result,
        validate_documents,
        build_system_result,
        build_registry,
        run_verifier,
    ) = _load_officeval(officeval_root)

    timeout_seconds = args.timeout_seconds if args.timeout_seconds is not None else cfg.DEFAULT_TASK_TIMEOUT_SECONDS
    run_dir = args.run_dir.resolve()
    run = json.loads((run_dir / "run.json").read_text(encoding="utf-8"))
    cfg.validate_config()
    registry = build_registry()
    tasks = _task_metadata(officeval_root, cfg)
    ids = sorted(registry.ids())
    com_ids = sorted(id_ for id_ in ids if id_ in cfg.COM_REQUIRED_VERIFIER_IDS)
    non_com_ids = [id_ for id_ in ids if id_ not in cfg.COM_REQUIRED_VERIFIER_IDS]

    winvm = WinVMConfig(
        shared=args.winvm_shared.resolve() if args.winvm_shared is not None else None,
        ssh_key=args.winvm_ssh_key.resolve() if args.winvm_ssh_key is not None else None,
        host=args.winvm_host,
        port=args.winvm_port,
        user=args.winvm_user,
        share_unc=args.winvm_share_unc,
        python=args.winvm_python,
        poll_seconds=args.winvm_poll_seconds,
        keep_job=args.keep_winvm_job,
    )
    if com_mode == "winvm" and com_ids:
        _preflight_winvm(winvm)

    score_dir = run_dir / "score"
    episodes = _episodes(run_dir, ids, cfg)
    slots = _assign_slots(episodes)
    dataset = args.dataset or _dataset(episodes)

    previous_sanity: dict | None = None
    scored: dict[tuple[int | str, str], dict] = {}

    if args.rescore_com:
        if not (score_dir / "submissions").is_dir() or not (score_dir / "results").is_dir():
            raise SystemExit(
                f"--rescore-com requires existing {score_dir / 'submissions'} and {score_dir / 'results'}; "
                "run full scoring without --rescore-com first."
            )
        old_summary_path = score_dir / "summary.json"
        if old_summary_path.is_file():
            previous_sanity = json.loads(old_summary_path.read_text(encoding="utf-8")).get("sanity")

        missing_linux: list[str] = []
        for slot in sorted(slots):
            for id_ in non_com_ids:
                path = score_dir / "results" / f"r{slot}" / f"{id_}.json"
                if not path.is_file():
                    missing_linux.append(f"r{slot}/{id_}.json")
                else:
                    scored[(slot, id_)] = json.loads(path.read_text(encoding="utf-8"))
        if missing_linux:
            raise SystemExit(
                f"--rescore-com found {len(missing_linux)} missing non-COM result files (e.g. {missing_linux[:5]}); "
                "run full scoring without --rescore-com first."
            )

        com_slots: list[int | str] = list(sorted(slots))
        inputs_results_dir = score_dir / "results" / "inputs"
        if (score_dir / "submissions" / "inputs").is_dir() and inputs_results_dir.is_dir():
            if all((inputs_results_dir / f"{id_}.json").is_file() for id_ in non_com_ids):
                for id_ in non_com_ids:
                    scored[("inputs", id_)] = json.loads((inputs_results_dir / f"{id_}.json").read_text(encoding="utf-8"))
                com_slots.append("inputs")

        if com_ids:
            scored.update(
                _run_winvm_com(
                    winvm, officeval_root, cfg, score_dir / "submissions", com_slots, com_ids, timeout_seconds
                )
            )
    else:
        if score_dir.exists():
            shutil.rmtree(score_dir)

        for slot, by_id in slots.items():
            for id_, episode in by_id.items():
                _stage(episode, score_dir / "submissions" / f"r{slot}" / cfg.dir_name(id_))
        if dataset is not None:
            _stage_inputs(dataset, ids, score_dir / "submissions" / "inputs", officeval_root, cfg)

        all_slots: list[int | str] = [*sorted(slots), *(["inputs"] if dataset is not None else [])]
        linux_jobs: list[tuple[int | str, str, Path, bool]] = []
        for slot in all_slots:
            submission = score_dir / "submissions" / (slot if slot == "inputs" else f"r{slot}")
            submission.mkdir(parents=True, exist_ok=True)
            empty = {
                issue.id_
                for issue in validate_documents(submission)
                if issue.id_ is not None and issue.code in {"DIR_EMPTY", "NO_VALID_DOC"}
            }
            for id_ in ids:
                if com_mode == "winvm" and id_ in cfg.COM_REQUIRED_VERIFIER_IDS:
                    continue
                linux_jobs.append((slot, id_, submission / cfg.dir_name(id_), id_ in empty))

        def score_linux(job: tuple[int | str, str, Path, bool]) -> tuple[int | str, str, dict]:
            slot, id_, directory, is_empty = job
            started = datetime.datetime.now().astimezone().isoformat()
            if id_ in cfg.COM_REQUIRED_VERIFIER_IDS:
                result = build_system_result(id_, None, "skipped", "Office COM skipped (--skip-com)", 0.0, started)
            elif is_empty or not directory.is_dir():
                result = _build_dim1_format_failure_result(id_)
            else:
                result = run_verifier(
                    id_,
                    registry.path_for(id_),
                    directory,
                    started,
                    timeout_seconds=timeout_seconds,
                    com_enabled=False,
                )
            return slot, id_, result

        with concurrent.futures.ThreadPoolExecutor(args.workers) as pool:
            for slot, id_, result in tqdm(
                pool.map(score_linux, linux_jobs),
                total=len(linux_jobs),
                desc="Linux verifiers",
                unit="task",
                disable=None,
            ):
                scored[(slot, id_)] = result

        if com_mode == "winvm" and com_ids:
            scored.update(
                _run_winvm_com(
                    winvm, officeval_root, cfg, score_dir / "submissions", all_slots, com_ids, timeout_seconds
                )
            )
        elif com_mode == "skip" and com_ids:
            print(
                f"[officeval] WARNING: skipped {len(com_ids)} COM-required verifiers ({', '.join(com_ids)}) "
                f"because --skip-com was set; paper results score all {len(ids)} tasks via winvm.",
                file=sys.stderr,
            )

    baseline = {id_: scored.pop(("inputs", id_)) for id_ in ids if ("inputs", id_) in scored}
    for id_, result in sorted(baseline.items()):
        target = score_dir / "results" / "inputs" / f"{id_}.json"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(result, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")

    lines = []
    for (slot, id_), result in sorted(scored.items()):
        assert isinstance(slot, int)
        episode = slots[slot].get(id_)
        target = score_dir / "results" / f"r{slot}" / f"{id_}.json"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(result, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
        lines.append({
            "slot": slot,
            "id": id_,
            "episode": episode["key"] if episode else None,
            "episode_status": episode["status"] if episode else "absent",
            "status": result["status"],
            "dim1_pass": result.get("dim1_pass"),
            "total_score": result.get("total_score"),
            "max_score": result.get("max_score"),
            "completion": completion(result),
            "file_name": result.get("file_name"),
            "error": result.get("error"),
        })
    with (score_dir / "results.jsonl").open("w", encoding="utf-8") as handle:
        for line in lines:
            handle.write(json.dumps(line, ensure_ascii=False) + "\n")

    summary = _summarise(
        run,
        ids,
        tasks,
        slots,
        lines,
        officeval_root=officeval_root,
        com_mode=com_mode,
        com_scored_ids=com_ids if com_mode == "winvm" else [],
    )
    if baseline:
        baseline_scorable = sum(1 for result in baseline.values() if result.get("status") != "skipped")
        summary["sanity"] = {
            "dataset": str(dataset) if dataset is not None else None,
            # The completion the untouched inputs earn over the scorable tasks, to read the score against.
            "inputs_completion": round(
                sum(completion(result) or 0.0 for result in baseline.values()) / max(1, baseline_scorable),
                4,
            ),
            "inputs_already_score": {
                id_: round(val, 4)
                for id_, result in sorted(baseline.items())
                if (val := completion(result))
            },
        }
    elif previous_sanity is not None:
        summary["sanity"] = previous_sanity
    else:
        summary["sanity"] = {
            "dataset": str(dataset) if dataset is not None else None,
            "inputs_completion": None,
            "inputs_already_score": {},
        }

    (score_dir / "summary.json").write_text(json.dumps(summary, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
    print(
        json.dumps(
            {
                key: summary[key]
                for key in ("com_mode", "skipped", "slots", "overall", "episode_status", "verifier_status")
            },
            indent=1,
            ensure_ascii=False,
        )
    )


def completion(result: dict) -> float | None:
    """The official completion rate as a fraction; None for a skipped verifier."""
    if result["status"] == "skipped":
        return None
    total, maximum = result.get("total_score"), result.get("max_score")
    if result["status"] != "ok" or not result.get("dim1_pass"):
        return 0.0
    if not isinstance(total, (int, float)) or not isinstance(maximum, (int, float)) or maximum <= 0:
        return 0.0
    return max(0.0, total) / maximum


def _task_metadata(officeval_root: Path, cfg: Any) -> dict[str, dict]:
    """The checkout's task definitions by three-digit id, for the breakdowns."""
    tasks = {}
    for path in sorted((officeval_root / "data/tasks").glob("officeval_*.json")):
        task = json.loads(path.read_text(encoding="utf-8"))
        tasks[task["id"].removeprefix(cfg.DIR_PREFIX)] = task
    return tasks


def _episodes(run_dir: Path, ids: list[str], cfg: Any) -> dict[str, list[dict]]:
    found: dict[str, list[dict]] = {}
    for id_ in ids:
        task_dir = run_dir / "episodes" / cfg.dir_name(id_)
        for episode_dir in sorted(task_dir.iterdir()) if task_dir.is_dir() else ():
            record_path = episode_dir / "episode.json"
            record = json.loads(record_path.read_text(encoding="utf-8")) if record_path.is_file() else None
            if record is None:
                status = "crashed"  # the task writes its record last; none means it never got there
            elif not record["collected"]:
                status = "no_output"
            else:
                status = "delivered"
            found.setdefault(id_, []).append(
                {"key": episode_dir.name, "dir": episode_dir, "record": record, "status": status}
            )
    return found


def _assign_slots(episodes: dict[str, list[dict]]) -> dict[int, dict[str, dict]]:
    """``rollout-<n>`` to slot n; episodes without an ordinal fill the free slots in key order."""
    slots: dict[int, dict[str, dict]] = collections.defaultdict(dict)
    for id_, group in episodes.items():
        numbered = {int(e["key"].split("-")[1]): e for e in group if e["key"].startswith("rollout-")}
        for slot, episode in numbered.items():
            slots[slot][id_] = episode
        slot = 0
        for episode in (e for e in group if not e["key"].startswith("rollout-")):
            while slot in numbered:
                slot += 1
            slots[slot][id_] = episode
            slot += 1
    return dict(slots) or {0: {}}


def _dataset(episodes: dict[str, list[dict]]) -> Path | None:
    """The snapshot the pool was built from, as the episodes recorded it."""
    for group in episodes.values():
        for episode in group:
            if episode["record"] and (episode["record"].get("record") or {}).get("dataset"):
                return Path(episode["record"]["record"]["dataset"])
    return None


def _stage_inputs(dataset: Path, ids: list[str], target: Path, officeval_root: Path, cfg: Any) -> None:
    """Every task's Office inputs as a submission of their own, by the runner's own extensions."""
    runner_root = str(officeval_root / "officeval_runner")
    if runner_root not in sys.path:
        sys.path.insert(0, runner_root)
    from src.workspace import OFFICE_EXTENSIONS  # noqa: PLC0415 -- the runner's own list

    for id_ in ids:
        definition = json.loads((dataset / "tasks" / f"{cfg.dir_name(id_)}.json").read_text(encoding="utf-8"))
        for item in definition["origin_files"]:
            if Path(item["dest"]).suffix.lower() in OFFICE_EXTENSIONS:
                destination = target / cfg.dir_name(id_) / item["dest"]
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(dataset / "task_files" / cfg.dir_name(id_) / item["dest"], destination)


def _stage(episode: dict, target: Path) -> None:
    """The episode's deliverables at their paths under ``/workspace``, with the agent's mtimes."""
    record = episode["record"]
    target.mkdir(parents=True, exist_ok=True)
    if record is None:
        return
    for path in record["collected"]:
        relative = Path(path).relative_to(f"/{WORKSPACE}")
        destination = target / relative
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(episode["dir"] / "files" / path.lstrip("/"), destination)
        mtime = (record.get("mtime_ns") or {}).get(path)
        if mtime is not None:
            os.utime(destination, ns=(mtime, mtime))


def _summarise(
    run: dict,
    ids: list[str],
    tasks: dict,
    slots: dict,
    lines: list[dict],
    *,
    officeval_root: Path,
    com_mode: str,
    com_scored_ids: list[str],
) -> dict:
    def mean(values: list[float]) -> float:
        return round(sum(values) / len(values), 4) if values else 0.0

    by_key = {(line["slot"], line["id"]): line for line in lines}
    skipped = sorted({line["id"] for line in lines if line["status"] == "skipped"})
    scorable = [id_ for id_ in ids if id_ not in skipped]

    def figures(slot_list: list[int], task_ids: list[str]) -> dict:
        """Per task the mean over slots, then the mean over tasks."""
        per_task = {
            id_: [by_key[(slot, id_)]["completion"] or 0.0 for slot in slot_list] for id_ in task_ids
        }
        passed = {id_: [bool(by_key[(slot, id_)]["dim1_pass"]) for slot in slot_list] for id_ in task_ids}
        return {
            "tasks": len(task_ids),
            "completion": mean([mean(values) for values in per_task.values()]),
            "full_completion": mean([mean([float(v == 1.0) for v in values]) for values in per_task.values()]),
            "dim1_pass": mean([mean([float(p) for p in values]) for values in passed.values()]),
        }

    slot_list = sorted(slots)
    groups = {
        field: sorted({tasks[id_][field] for id_ in scorable if id_ in tasks})
        for field in ("operation_intent", "domain")
    }
    return {
        "run_id": run["run_id"],
        "policy": run["submits"][-1]["policy"],
        "scored_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "officeval_commit": subprocess.run(
            ["git", "-C", str(officeval_root), "rev-parse", "HEAD"], capture_output=True, text=True
        ).stdout.strip(),
        "python": sys.executable,
        "optional_tools": {tool: shutil.which(tool) for tool in OPTIONAL_TOOLS},
        "com_mode": com_mode,
        "com_scored_ids": list(com_scored_ids),
        "skipped": skipped,
        "slots": {
            f"r{slot}": {"scorable": figures([slot], scorable), "all": figures([slot], ids)} for slot in slot_list
        },
        "overall": {
            "scorable": figures(slot_list, scorable),
            "all": figures(slot_list, ids),
            **{
                f"{field}={value}": figures(
                    slot_list,
                    [id_ for id_ in scorable if id_ in tasks and tasks[id_][field] == value],
                )
                for field, values in groups.items()
                for value in values
            },
        },
        "episode_status": dict(collections.Counter(line["episode_status"] for line in lines if line["id"] in scorable)),
        "verifier_status": dict(collections.Counter(line["status"] for line in lines)),
        # Scored 0 because the verifier failed or ran out of time, not because the output was judged.
        "errors": {
            f"r{line['slot']}/{line['id']}": line["error"] for line in lines if line["status"] in ("error", "timeout")
        },
    }


if __name__ == "__main__":
    main()
