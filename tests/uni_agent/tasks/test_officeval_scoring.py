from __future__ import annotations

import importlib.util
import json
import re
import subprocess
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

OFFICEVAL_SCORING_DIR = Path(__file__).resolve().parents[3] / "examples/external_bench/scoring/officeval"
SCORE_PY = OFFICEVAL_SCORING_DIR / "score.py"
RUN_WIN_COM_PY = OFFICEVAL_SCORING_DIR / "run_win_com.py"


def _load_score_module():
    spec = importlib.util.spec_from_file_location("officeval_score_driver", SCORE_PY)
    assert spec is not None and spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    return mod


@pytest.fixture
def score_mod(monkeypatch):
    """Load examples/external_bench/scoring/officeval/score.py with clean sys.path / sys.modules."""
    orig_path = list(sys.path)
    for key in list(sys.modules):
        if key in {"core", "src", "officeval_score_driver"} or key.startswith(("core.", "src.")):
            monkeypatch.delitem(sys.modules, key, raising=False)
    mod = _load_score_module()
    yield mod
    sys.path[:] = orig_path
    for key in list(sys.modules):
        if key in {"core", "src", "officeval_score_driver"} or key.startswith(("core.", "src.")):
            sys.modules.pop(key, None)


def _make_fake_officeval_checkout(root: Path, *, com_ids: tuple[str, ...] = ("001", "003")) -> None:
    """Create a minimal OmegaUse-OfficeVal checkout supporting both Linux and winvm COM paths."""
    (root / "core").mkdir(parents=True)
    (root / "verifiers").mkdir(parents=True)
    (root / "data" / "tasks").mkdir(parents=True)
    (root / "officeval_runner" / "src").mkdir(parents=True)

    (root / "core" / "__init__.py").write_text("", encoding="utf-8")
    (root / "core" / "config.py").write_text(
        f"""from pathlib import Path
PROJECT_ROOT = Path(__file__).resolve().parent.parent
VERIFIERS_DIR = PROJECT_ROOT / "verifiers"
DIR_PREFIX = "officeval_"
VALID_IDS = frozenset({{"001", "002", "003"}})
COM_REQUIRED_VERIFIER_IDS = frozenset({set(com_ids)!r})
ALLOWED_DOC_EXTENSIONS = frozenset({{".docx", ".xlsx", ".pptx", ".pdf"}})
DEFAULT_TASK_TIMEOUT_SECONDS = 60

def dir_name(id_: str) -> str:
    return f"{{DIR_PREFIX}}{{id_}}"

def validate_config() -> None:
    assert VERIFIERS_DIR.is_dir()
""",
        encoding="utf-8",
    )
    (root / "core" / "result_store.py").write_text(
        """from __future__ import annotations

def build_system_result(id_, inner, status, error, duration_seconds, started_at, retried=False):
    if inner is None:
        return {
            "id": id_,
            "file_name": None,
            "status": status,
            "error": error,
            "dim1_pass": False,
            "dim1_reason": "",
            "dim2_items": [],
            "total_score": 0,
            "max_score": 0,
            "duration_seconds": duration_seconds,
            "started_at": started_at,
            "finished_at": started_at,
            "retried": retried,
        }
    return {**inner, "status": status, "error": error, "duration_seconds": duration_seconds, "started_at": started_at, "retried": retried}
""",
        encoding="utf-8",
    )
    (root / "core" / "batch_runner.py").write_text(
        """from __future__ import annotations

def _build_dim1_format_failure_result(id_: str) -> dict:
    return {
        "id": id_,
        "file_name": None,
        "status": "ok",
        "error": None,
        "dim1_pass": False,
        "dim1_reason": "empty or no valid doc",
        "dim2_items": [],
        "total_score": 0,
        "max_score": 0,
    }
""",
        encoding="utf-8",
    )
    (root / "core" / "document_validator.py").write_text(
        """from __future__ import annotations
from dataclasses import dataclass
from pathlib import Path
from . import config as cfg

@dataclass
class Issue:
    id_: str | None
    code: str

def validate_documents(workspace_dir: Path) -> list[Issue]:
    issues: list[Issue] = []
    for id_ in sorted(cfg.VALID_IDS):
        d = workspace_dir / cfg.dir_name(id_)
        if not d.is_dir():
            continue
        files = [p for p in d.iterdir() if p.is_file()]
        if not files:
            issues.append(Issue(id_=id_, code="DIR_EMPTY"))
        elif not any(p.suffix.lower() in cfg.ALLOWED_DOC_EXTENSIONS for p in files):
            issues.append(Issue(id_=id_, code="NO_VALID_DOC"))
    return issues
""",
        encoding="utf-8",
    )
    (root / "core" / "verifier_registry.py").write_text(
        """from __future__ import annotations
from pathlib import Path
from . import config as cfg

class VerifierRegistry:
    def __init__(self, mapping: dict[str, Path]):
        self._mapping = mapping
    def ids(self) -> list[str]:
        return sorted(self._mapping)
    def path_for(self, id_: str) -> Path:
        return self._mapping[id_]

def build_registry() -> VerifierRegistry:
    mapping = {}
    for id_ in sorted(cfg.VALID_IDS):
        p = cfg.VERIFIERS_DIR / f"officeval_{id_}_verifier.py"
        if not p.is_file():
            raise RuntimeError(f"missing {p}")
        mapping[id_] = p
    return VerifierRegistry(mapping)
""",
        encoding="utf-8",
    )
    (root / "core" / "worker.py").write_text(
        """from __future__ import annotations
import json
from pathlib import Path
from . import config as cfg
from .result_store import build_system_result

def run_verifier(id_, verifier_path, document_dir, started_at, timeout_seconds=None, com_enabled=True):
    if not com_enabled and id_ in cfg.COM_REQUIRED_VERIFIER_IDS:
        return build_system_result(id_, None, "skipped", "COM disabled", 0.0, started_at)
    files = sorted(p for p in Path(document_dir).iterdir() if p.is_file())
    newest = max(files, key=lambda p: p.stat().st_mtime_ns)
    payload = newest.read_text(encoding="utf-8")
    if "GRACE_EXPIRED" in payload:
        return build_system_result(id_, None, "error", "pywintypes.com_error: 0xC004F009", 0.1, started_at)
    score = 10 if ("PASS" in payload and (id_ not in cfg.COM_REQUIRED_VERIFIER_IDS or com_enabled)) else 2
    inner = {
        "id": id_,
        "file_name": newest.name,
        "dim1_pass": True,
        "dim1_reason": "",
        "dim2_items": [],
        "total_score": score,
        "max_score": 10,
        "com_used": bool(com_enabled and id_ in cfg.COM_REQUIRED_VERIFIER_IDS),
    }
    return build_system_result(id_, inner, "ok", None, 0.1, started_at)
""",
        encoding="utf-8",
    )

    for id_, intent, domain in (
        ("001", "Reformat", "Academic Papers"),
        ("002", "Extract", "Business Operations"),
        ("003", "Reformat", "Academic Papers"),
    ):
        (root / "verifiers" / f"officeval_{id_}_verifier.py").write_text(
            f"# dummy verifier {id_}\n", encoding="utf-8"
        )
        (root / "data" / "tasks" / f"officeval_{id_}.json").write_text(
            json.dumps({"id": f"officeval_{id_}", "operation_intent": intent, "domain": domain}),
            encoding="utf-8",
        )

    (root / "officeval_runner" / "src" / "workspace.py").write_text(
        'OFFICE_EXTENSIONS = {".docx", ".xlsx", ".pptx", ".pdf"}\n', encoding="utf-8"
    )


def _make_fake_run(
    tmp_path: Path,
    *,
    com001_content: str = "PASS",
    com003_empty: bool = False,
    with_dataset: bool = True,
) -> tuple[Path, Path | None]:
    dataset_dir: Path | None = None
    if with_dataset:
        dataset_dir = tmp_path / "dataset"
        (dataset_dir / "tasks").mkdir(parents=True)
        for id_ in ("001", "002", "003"):
            (dataset_dir / "tasks" / f"officeval_{id_}.json").write_text(
                json.dumps({"origin_files": [{"dest": f"in_{id_}.docx"}]}), encoding="utf-8"
            )
            tf = dataset_dir / "task_files" / f"officeval_{id_}"
            tf.mkdir(parents=True)
            (tf / f"in_{id_}.docx").write_text("BASE", encoding="utf-8")

    run_dir = tmp_path / "run_demo"
    run_dir.mkdir(parents=True)
    (run_dir / "run.json").write_text(
        json.dumps({"run_id": "20261216_000000", "submits": [{"policy": "OfficeRL-9B"}]}),
        encoding="utf-8",
    )

    def write_episode(id_: str, files: dict[str, tuple[str, int]]) -> None:
        ep_dir = run_dir / "episodes" / f"officeval_{id_}" / "rollout-0"
        collected = []
        mtime_ns = {}
        for rel, (content, ts_ns) in files.items():
            full = ep_dir / "files" / "workspace" / rel
            full.parent.mkdir(parents=True, exist_ok=True)
            full.write_text(content, encoding="utf-8")
            ws_path = f"/workspace/{rel}"
            collected.append(ws_path)
            mtime_ns[ws_path] = ts_ns
        ep_dir.mkdir(parents=True, exist_ok=True)
        record = {
            "collected": collected,
            "mtime_ns": mtime_ns,
            "record": {"dataset": str(dataset_dir)} if dataset_dir else {},
        }
        (ep_dir / "episode.json").write_text(json.dumps(record), encoding="utf-8")

    # 001 (COM): two files where the newer mtime_ns has PASS (verifies mtime preservation through winvm staging)
    write_episode("001", {"old.docx": ("FAIL", 1_700_000_000_000_000_000), "new.docx": (com001_content, 1_700_000_100_000_000_000)})
    # 002 (non-COM Linux): PASS
    write_episode("002", {"out.docx": ("PASS", 1_700_000_000_000_000_000)})
    # 003 (COM): either PASS or no_output (tests dim1 failure inside winvm)
    write_episode("003", {} if com003_empty else {"out.docx": ("PASS", 1_700_000_000_000_000_000)})
    return run_dir, dataset_dir


def test_default_mode_refuses_silent_skip_without_winvm_shared(score_mod, tmp_path, monkeypatch):
    officeval_root = tmp_path / "ov"
    _make_fake_officeval_checkout(officeval_root)
    run_dir, _ = _make_fake_run(tmp_path, with_dataset=False)
    monkeypatch.delenv("OFFICEVAL_WINVM_SHARED", raising=False)
    monkeypatch.delenv("OFFICEVAL_WINVM_SSH_KEY", raising=False)

    with pytest.raises(SystemExit) as exc:
        score_mod.main([str(run_dir), "--officeval", str(officeval_root), "--workers", "1"])

    msg = str(exc.value)
    assert "dockurr/windows" in msg
    assert "--winvm-shared" in msg
    assert "--skip-com" in msg
    assert not (run_dir / "score").exists()


def test_skip_com_warns_and_reports_skipped_on_stdout(score_mod, tmp_path, capsys):
    officeval_root = tmp_path / "ov"
    _make_fake_officeval_checkout(officeval_root)
    run_dir, _ = _make_fake_run(tmp_path, with_dataset=True)

    score_mod.main([str(run_dir), "--officeval", str(officeval_root), "--workers", "1", "--skip-com"])

    captured = capsys.readouterr()
    assert "WARNING: skipped 2 COM-required verifiers (001, 003)" in captured.err
    stdout_summary = json.loads(captured.out)
    assert stdout_summary["com_mode"] == "skip"
    assert stdout_summary["skipped"] == ["001", "003"]
    assert stdout_summary["overall"]["scorable"]["tasks"] == 1
    assert stdout_summary["overall"]["scorable"]["completion"] == 1.0
    assert stdout_summary["overall"]["all"]["tasks"] == 3
    assert stdout_summary["overall"]["all"]["completion"] == round(1 / 3, 4)

    summary = json.loads((run_dir / "score" / "summary.json").read_text(encoding="utf-8"))
    assert summary["com_mode"] == "skip"
    assert summary["com_scored_ids"] == []
    assert summary["skipped"] == ["001", "003"]
    assert summary["sanity"]["inputs_completion"] == 0.2
    assert (run_dir / "score" / "results" / "inputs" / "002.json").is_file()


def test_winvm_end_to_end_stages_dispatches_preserves_mtime_and_cleans_up(score_mod, tmp_path, monkeypatch, capsys):
    officeval_root = tmp_path / "ov"
    _make_fake_officeval_checkout(officeval_root)
    run_dir, _ = _make_fake_run(tmp_path, com003_empty=True, with_dataset=True)
    winvm_shared = tmp_path / "winvm_shared"
    winvm_shared.mkdir()
    ssh_key = tmp_path / "id_ed25519"
    ssh_key.write_text("dummy", encoding="utf-8")

    observed: dict[str, object] = {}

    def fake_run_ssh(winvm, remote_command, timeout=30):
        if "Test-Path" in remote_command:
            match = re.search(r"\\\\host\.lan\\Data\\(\.officeval_probe_[^']+)", remote_command)
            assert match is not None
            assert (winvm_shared / match.group(1)).is_file()
            observed["preflight_ok"] = True
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        if "mk_task.cmd" in remote_command:
            match = re.search(r"\\\\host\.lan\\Data\\(ovcom_[^\\]+)\\mk_task\.cmd", remote_command)
            assert match is not None
            job_dir = winvm_shared / match.group(1)
            observed["job_dir"] = job_dir
            # Verify CRLF scripts and host-side pre-creation of result directories.
            mk_bytes = (job_dir / "mk_task.cmd").read_bytes()
            run_bytes = (job_dir / "run.cmd").read_bytes()
            assert b"\r\n" in mk_bytes and b"/sc once /st 00:00 /it /f" in mk_bytes
            assert b"PYTHONUTF8=1\r\n" in run_bytes and b"--ids 001,003" in run_bytes
            assert (job_dir / "results" / "r0").is_dir()
            assert (job_dir / "results" / "inputs").is_dir()
            # Verify mtime preservation on staged COM files.
            old_stat = (job_dir / "submissions" / "r0" / "officeval_001" / "old.docx").stat()
            new_stat = (job_dir / "submissions" / "r0" / "officeval_001" / "new.docx").stat()
            assert new_stat.st_mtime_ns > old_stat.st_mtime_ns

            # Run the actual run_win_com.py script locally to verify VM-side logic end-to-end.
            proc = subprocess.run(
                [
                    sys.executable,
                    str(job_dir / "run_win_com.py"),
                    "--officeval",
                    str(job_dir / "code"),
                    "--submissions-root",
                    str(job_dir / "submissions"),
                    "--out-root",
                    str(job_dir / "results"),
                    "--ids",
                    "001,003",
                    "--timeout",
                    "60",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            (job_dir / "win_eval.log").write_text(proc.stdout + proc.stderr, encoding="utf-8")
            (job_dir / "done.txt").write_text(f"{proc.returncode}\n", encoding="utf-8")
            return SimpleNamespace(returncode=0, stdout="SUCCESS", stderr="")
        if "schtasks /delete" in remote_command:
            observed["deleted_task"] = True
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        raise AssertionError(f"unexpected SSH command: {remote_command}")

    monkeypatch.setattr(score_mod, "_run_ssh", fake_run_ssh)

    score_mod.main([
        str(run_dir),
        "--officeval",
        str(officeval_root),
        "--workers",
        "1",
        "--winvm-shared",
        str(winvm_shared),
        "--winvm-ssh-key",
        str(ssh_key),
        "--winvm-poll-seconds",
        "0.01",
    ])

    assert observed["preflight_ok"] is True
    assert observed["deleted_task"] is True
    assert not observed["job_dir"].exists()  # cleaned up on success

    summary = json.loads((run_dir / "score" / "summary.json").read_text(encoding="utf-8"))
    assert summary["com_mode"] == "winvm"
    assert summary["com_scored_ids"] == ["001", "003"]
    assert summary["skipped"] == []
    assert summary["overall"]["scorable"]["tasks"] == 3
    assert summary["overall"]["all"]["tasks"] == 3
    # 001=1.0 (COM PASS), 002=1.0 (Linux PASS), 003=0.0 (COM empty -> dim1 fail)
    assert summary["overall"]["scorable"]["completion"] == round(2 / 3, 4)
    assert summary["overall"]["all"]["completion"] == round(2 / 3, 4)
    assert summary["overall"]["all"]["dim1_pass"] == round(2 / 3, 4)
    # Untouched inputs scored 2/10 = 0.2 on all 3 tasks (including COM tasks!)
    assert summary["sanity"]["inputs_completion"] == 0.2
    assert sorted(summary["sanity"]["inputs_already_score"]) == ["001", "002", "003"]

    r001 = json.loads((run_dir / "score" / "results" / "r0" / "001.json").read_text(encoding="utf-8"))
    assert r001["com_used"] is True
    assert r001["file_name"] == "new.docx"
    r003 = json.loads((run_dir / "score" / "results" / "r0" / "003.json").read_text(encoding="utf-8"))
    assert r003["status"] == "ok" and r003["dim1_pass"] is False

    stdout_summary = json.loads(capsys.readouterr().out)
    assert stdout_summary["com_mode"] == "winvm"
    assert stdout_summary["skipped"] == []


def test_rescore_com_backfills_skip_com_run_without_rerunning_linux(score_mod, tmp_path, monkeypatch):
    officeval_root = tmp_path / "ov"
    _make_fake_officeval_checkout(officeval_root)
    run_dir, _ = _make_fake_run(tmp_path, with_dataset=True)
    winvm_shared = tmp_path / "winvm_shared"
    winvm_shared.mkdir()

    # Step 1: initial Linux-only --skip-com run
    score_mod.main([str(run_dir), "--officeval", str(officeval_root), "--workers", "1", "--skip-com"])
    before = json.loads((run_dir / "score" / "summary.json").read_text(encoding="utf-8"))
    assert before["skipped"] == ["001", "003"]

    # Stamp a sentinel inside r0/002.json to prove --rescore-com reuses Linux results without overwriting them.
    r002_path = run_dir / "score" / "results" / "r0" / "002.json"
    r002 = json.loads(r002_path.read_text(encoding="utf-8"))
    r002["sentinel"] = "kept_from_linux"
    r002_path.write_text(json.dumps(r002), encoding="utf-8")

    # Step 2: --rescore-com via winvm
    def fake_run_ssh(winvm, remote_command, timeout=30):
        if "Test-Path" in remote_command or "schtasks /delete" in remote_command:
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        if "mk_task.cmd" in remote_command:
            match = re.search(r"\\\\host\.lan\\Data\\(ovcom_[^\\]+)\\mk_task\.cmd", remote_command)
            assert match is not None
            job_dir = winvm_shared / match.group(1)
            proc = subprocess.run(
                [
                    sys.executable,
                    str(job_dir / "run_win_com.py"),
                    "--officeval",
                    str(job_dir / "code"),
                    "--submissions-root",
                    str(job_dir / "submissions"),
                    "--out-root",
                    str(job_dir / "results"),
                    "--ids",
                    "001,003",
                    "--timeout",
                    "60",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            (job_dir / "done.txt").write_text(f"{proc.returncode}\n", encoding="utf-8")
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        raise AssertionError(remote_command)

    monkeypatch.setattr(score_mod, "_run_ssh", fake_run_ssh)
    score_mod.main([
        str(run_dir),
        "--officeval",
        str(officeval_root),
        "--rescore-com",
        "--winvm-shared",
        str(winvm_shared),
        "--winvm-poll-seconds",
        "0.01",
    ])

    after = json.loads((run_dir / "score" / "summary.json").read_text(encoding="utf-8"))
    assert after["com_mode"] == "winvm"
    assert after["skipped"] == []
    assert after["overall"]["scorable"]["tasks"] == 3
    assert after["overall"]["all"]["completion"] == 1.0
    assert json.loads(r002_path.read_text(encoding="utf-8"))["sentinel"] == "kept_from_linux"


def test_winvm_grace_license_error_warns_and_nonzero_exit_preserves_job_dir(score_mod, tmp_path, monkeypatch, capsys):
    officeval_root = tmp_path / "ov"
    _make_fake_officeval_checkout(officeval_root)
    run_dir, _ = _make_fake_run(tmp_path, com001_content="GRACE_EXPIRED", with_dataset=False)
    winvm_shared = tmp_path / "winvm_shared"
    winvm_shared.mkdir()

    def fake_run_ssh_grace(winvm, remote_command, timeout=30):
        if "Test-Path" in remote_command or "schtasks /delete" in remote_command:
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        if "mk_task.cmd" in remote_command:
            match = re.search(r"\\\\host\.lan\\Data\\(ovcom_[^\\]+)\\mk_task\.cmd", remote_command)
            job_dir = winvm_shared / match.group(1)
            proc = subprocess.run(
                [
                    sys.executable,
                    str(job_dir / "run_win_com.py"),
                    "--officeval",
                    str(job_dir / "code"),
                    "--submissions-root",
                    str(job_dir / "submissions"),
                    "--out-root",
                    str(job_dir / "results"),
                    "--ids",
                    "001,003",
                    "--timeout",
                    "60",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            (job_dir / "done.txt").write_text(f"{proc.returncode}\n", encoding="utf-8")
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        raise AssertionError(remote_command)

    monkeypatch.setattr(score_mod, "_run_ssh", fake_run_ssh_grace)
    score_mod.main([
        str(run_dir),
        "--officeval",
        str(officeval_root),
        "--workers",
        "1",
        "--winvm-shared",
        str(winvm_shared),
        "--winvm-poll-seconds",
        "0.01",
    ])
    err = capsys.readouterr().err
    assert "OSPP.VBS" in err
    assert "--rescore-com" in err

    # Non-zero done.txt fails loudly and preserves the staged winvm job folder for inspection.
    def fake_run_ssh_fail(winvm, remote_command, timeout=30):
        if "Test-Path" in remote_command or "schtasks /delete" in remote_command:
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        if "mk_task.cmd" in remote_command:
            match = re.search(r"\\\\host\.lan\\Data\\(ovcom_[^\\]+)\\mk_task\.cmd", remote_command)
            job_dir = winvm_shared / match.group(1)
            (job_dir / "win_eval.log").write_text("Traceback: boom\n", encoding="utf-8")
            (job_dir / "done.txt").write_text("1\n", encoding="utf-8")
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        raise AssertionError(remote_command)

    monkeypatch.setattr(score_mod, "_run_ssh", fake_run_ssh_fail)
    with pytest.raises(RuntimeError, match="exited with code 1"):
        score_mod.main([
            str(run_dir),
            "--officeval",
            str(officeval_root),
            "--workers",
            "1",
            "--winvm-shared",
            str(winvm_shared),
            "--winvm-poll-seconds",
            "0.01",
        ])
    remaining = list(winvm_shared.glob("ovcom_*"))
    assert len(remaining) == 1
    assert (remaining[0] / "win_eval.log").is_file()


def test_preflight_reports_missing_python_and_unmounted_share(score_mod, tmp_path, monkeypatch):
    shared = tmp_path / "shared"
    shared.mkdir()
    winvm = score_mod.WinVMConfig(shared=shared, ssh_key=None)

    monkeypatch.setattr(score_mod, "_run_ssh", lambda *a, **kw: SimpleNamespace(returncode=11, stdout="", stderr=""))
    with pytest.raises(SystemExit, match="Python executable not found"):
        score_mod._preflight_winvm(winvm)

    monkeypatch.setattr(score_mod, "_run_ssh", lambda *a, **kw: SimpleNamespace(returncode=12, stdout="", stderr=""))
    with pytest.raises(SystemExit, match="not visible inside winvm"):
        score_mod._preflight_winvm(winvm)

    # Probe file must be cleaned up on failure as well.
    assert list(shared.glob(".officeval_probe_*")) == []
