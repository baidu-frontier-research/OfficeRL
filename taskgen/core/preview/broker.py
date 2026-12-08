"""The task's preview broker: the one process that runs LibreOffice and pdftoppm for an agent's managed preview commands.

An agent's shell runs the logical libreoffice, soffice and pdftoppm in libexec, which send {operation, name} over
a FIFO; the broker serves it against the physical files the current turn is bound to. The agent can write those
directories while it runs, so every path is checked to be canonical and unlinked at the moment it is used, inputs
are opened without following links, and outputs are installed through a directory descriptor.
"""

from __future__ import annotations

import json
import os
import re
import select
import shutil
import signal
import stat
import subprocess
import tempfile
import threading
from pathlib import Path
from typing import Any

from ..office.renderer import HOST_LIBREOFFICE_ENVIRONMENT
from .commands import GENERATOR_PREVIEW_DIR_NAME

_PAGE_FILE = re.compile(r"page-(\d+)\.png")
_OFFICE_EXTENSIONS = frozenset({".docx", ".xlsx", ".pptx"})
_SAFE_ENV = frozenset(
    {"FONTCONFIG_FILE", "FONTCONFIG_PATH", "FONTCONFIG_SYSROOT", "HOME", "LANG", "LANGUAGE", "PATH", "TZ"}
)
_MAX_MESSAGE_BYTES = 4096
_POLL_TIMEOUT_MS = 50
_MAX_OFFICE_BYTES = 1024 * 1024 * 1024


class LibreOfficeRenderBroker:
    """Serve managed Office preview commands for one task."""

    def __init__(self, *, task_root: Path, timeout_seconds: int) -> None:
        self.task_root = _real_directory(task_root, "task root")
        self.timeout_seconds = timeout_seconds
        executable = shutil.which("libreoffice") or shutil.which("soffice")
        if executable is None:
            raise RuntimeError("LibreOffice executable was not found on the host PATH")
        self._libreoffice = Path(executable).resolve(strict=True)
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm is None:
            raise RuntimeError("pdftoppm was not found on the host PATH")
        self._pdftoppm = Path(pdftoppm).resolve(strict=True)
        self._environment = {
            name: value for name, value in os.environ.items() if name in _SAFE_ENV or name.startswith("LC_")
        }

        self._session = tempfile.TemporaryDirectory(prefix=".libreoffice-broker-")
        self.directory = Path(self._session.name).resolve(strict=True)
        request_pipe = self.directory / "request.fifo"
        response_pipe = self.directory / "response.fifo"
        os.mkfifo(request_pipe, 0o600)
        os.mkfifo(response_pipe, 0o600)
        pipe_flags = os.O_RDWR | os.O_NONBLOCK | os.O_NOFOLLOW
        self._request_fd = os.open(request_pipe, pipe_flags)
        self._response_fd = os.open(response_pipe, pipe_flags)
        # Wait with poll(2), not select(2): select cannot see a descriptor whose number
        # reaches FD_SETSIZE (1024, fixed at glibc compile time and unmoved by RLIMIT_NOFILE),
        # and a run with several hundred concurrent workers hands out numbers well past that.
        # Every broker above the line then lost its serving thread to ValueError the moment it
        # started, and only reported it at teardown. poll has no ceiling on descriptor numbers.
        self._request_poll = select.poll()
        self._request_poll.register(self._request_fd, select.POLLIN)
        self._response_poll = select.poll()
        self._response_poll.register(self._response_fd, select.POLLOUT)

        self._stop = threading.Event()
        self._process: subprocess.Popen[bytes] | None = None
        self._binding: tuple[Path, Path] | None = None
        self._binding_lock = threading.Lock()
        self._turn_lock = threading.Lock()
        self._thread_error: Exception | None = None
        self._thread = threading.Thread(target=self._serve, name="libreoffice-render-broker", daemon=True)

    def __enter__(self) -> LibreOfficeRenderBroker:
        self._thread.start()
        return self

    def bind(self, *, review_id: str | None, office_file: Path | None) -> None:
        """Bind logical preview commands to the current turn's physical paths, or to none; one turn at a time."""
        binding = (
            None
            if office_file is None
            else (Path(office_file), Path(office_file).parent / GENERATOR_PREVIEW_DIR_NAME / str(review_id))
        )
        self._turn_lock.acquire()
        with self._binding_lock:
            self._binding = binding

    def unbind(self) -> None:
        with self._binding_lock:
            self._binding = None
        self._turn_lock.release()

    def __exit__(self, exc_type: Any, _exc: Any, _traceback: Any) -> None:
        """Stop the service. A failure to stop is raised only when no exception is already leaving the task, so a
        teardown problem never replaces the error the task failed with."""
        self._stop.set()
        _signal_process(self._process, signal.SIGTERM)
        self._thread.join(timeout=5)
        if self._thread.is_alive():
            _signal_process(self._process, signal.SIGKILL)
            self._thread.join(timeout=5)

        if self._thread.is_alive():
            if exc_type is None:
                raise RuntimeError("LibreOffice broker did not stop cleanly")
            return

        os.close(self._request_fd)
        os.close(self._response_fd)
        self._session.cleanup()
        if exc_type is None and self._thread_error is not None:
            raise RuntimeError(
                f"LibreOffice broker service failed: {type(self._thread_error).__name__}: {self._thread_error}"
            ) from self._thread_error

    def _serve(self) -> None:
        try:
            buffer = b""
            while not self._stop.is_set():
                if not self._request_poll.poll(_POLL_TIMEOUT_MS):
                    continue
                buffer += os.read(self._request_fd, _MAX_MESSAGE_BYTES)
                if len(buffer) > _MAX_MESSAGE_BYTES:
                    buffer = b""
                    self._respond("", 2, "", "request exceeds 4096 bytes")
                    continue
                while b"\n" in buffer:
                    payload, buffer = buffer.split(b"\n", 1)
                    request_id = ""
                    try:
                        request = json.loads(payload.decode("utf-8"))
                        if not isinstance(request, dict) or set(request) != {"operation", "name", "id"}:
                            raise ValueError("request must contain operation, name and id")
                        request_id = request["id"] if isinstance(request["id"], str) else ""
                        returncode, output, error = self._handle(request["operation"], request["name"])
                    except Exception as exc:
                        returncode, output, error = 2, "", f"request rejected: {type(exc).__name__}: {exc}"
                    self._respond(request_id, returncode, output, error)
        except Exception as exc:
            self._thread_error = exc

    def _respond(self, request_id: str, returncode: int, output: str, error: str) -> None:
        payload = (
            json.dumps(
                {"returncode": returncode, "output": output, "error": error[:2048], "id": request_id[:64]},
                ensure_ascii=False,
                separators=(",", ":"),
            ).encode("utf-8")
            + b"\n"
        )
        remaining = memoryview(payload)
        while remaining:
            try:
                written = os.write(self._response_fd, remaining)
            except BlockingIOError:
                self._response_poll.poll(_POLL_TIMEOUT_MS)
                continue
            remaining = remaining[written:]

    def _handle(self, operation: Any, name: Any) -> tuple[int, str, str]:
        if not isinstance(operation, str) or not isinstance(name, str):
            raise ValueError("operation and name must be strings")

        with self._binding_lock:
            binding = self._binding
        if binding is None:
            raise ValueError("no preview target is bound to the current turn")
        office_file, review_root = binding

        if operation == "libreoffice":
            if name != office_file.name:
                raise ValueError("Office input does not match the current binding")
            return self._render(office_file, review_root)

        if operation == "pdftoppm":
            if name != f"{office_file.stem}.pdf":
                raise ValueError("PDF input does not match the current binding")
            return self._rasterize(office_file, review_root)
        raise ValueError(f"unsupported preview operation: {operation}")

    def _render(self, office_file: Path, review_root: Path) -> tuple[int, str, str]:
        """LibreOffice converts a private copy of the Office file in a scratch profile; the PDF goes to staging/."""
        office_file = _real_file(office_file, "Office input")
        output_dir = _real_directory(review_root / "staging", "output directory")
        workspace = office_file.parent
        if workspace.parent != self.task_root or office_file.suffix.lower() not in _OFFICE_EXTENSIONS:
            raise ValueError("Office input must be a DOCX, XLSX, or PPTX immediate child of a task workspace")

        with tempfile.TemporaryDirectory(prefix="taskgen-libreoffice-render-") as directory:
            root = Path(directory)
            paths = {name: root / name for name in ("output", "profile", "tmp", "cache", "config", "runtime")}
            for path in paths.values():
                path.mkdir(mode=0o700)

            trusted_input = root / office_file.name
            _copy_regular_file(office_file, trusted_input)

            environment = {
                **self._environment,
                "TMPDIR": str(paths["tmp"]),
                "XDG_CACHE_HOME": str(paths["cache"]),
                "XDG_CONFIG_HOME": str(paths["config"]),
                "XDG_RUNTIME_DIR": str(paths["runtime"]),
                "SAL_USE_VCLPLUGIN": "svp",
                **HOST_LIBREOFFICE_ENVIRONMENT,
            }
            command = [
                "/usr/bin/timeout",
                "--signal=TERM",
                "--kill-after=5",
                f"{self.timeout_seconds}s",
                str(self._libreoffice),
                f"-env:UserInstallation=file://{paths['profile']}",
                "--headless",
                "--norestore",
                "--nofirststartwizard",
                "--convert-to",
                "pdf",
                "--outdir",
                str(paths["output"]),
                str(trusted_input),
            ]
            process = subprocess.Popen(
                command,
                cwd=root,
                env=environment,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                start_new_session=True,
            )
            self._process = process
            try:
                stdout, stderr = process.communicate()
            finally:
                self._process = None

            error = (stderr + stdout)[:2048].decode("utf-8", errors="replace")
            expected_pdf = paths["output"] / f"{office_file.stem}.pdf"
            if process.returncode == 0 and expected_pdf.is_file():
                _install_pdf(output_dir, expected_pdf)
            elif process.returncode == 0:
                process.returncode = 1
                error += "taskgen.core: LibreOffice produced no expected PDF\n"
            else:
                error += f"taskgen.core: LibreOffice failed ({process.returncode})\n"
            return process.returncode, "", error

    def _rasterize(self, office_file: Path, review_root: Path) -> tuple[int, str, str]:
        """pdftoppm rasterizes staging/'s PDF in a scratch directory; the pages replace preview/'s, and their paths are printed."""
        staging = _real_directory(review_root / "staging", "staging directory")
        preview = _real_directory(review_root / "preview", "preview directory")
        rendered_pdf = _real_file(staging / f"{office_file.stem}.pdf", "rendered PDF")
        for stale in preview.glob("page-*.png"):
            stale.unlink()

        with tempfile.TemporaryDirectory(prefix=".taskgen-pdftoppm-", dir=review_root) as directory:
            temporary = Path(directory)
            command = [
                "/usr/bin/timeout",
                "--signal=TERM",
                "--kill-after=5",
                f"{self.timeout_seconds}s",
                str(self._pdftoppm),
                "-png",
                "-r",
                "144",
                str(rendered_pdf),
                str(temporary / "page"),
            ]
            process = subprocess.Popen(
                command,
                cwd=review_root,
                env=self._environment,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                start_new_session=True,
            )
            self._process = process
            try:
                stdout, stderr = process.communicate()
            finally:
                self._process = None

            output = stdout.decode("utf-8", errors="replace")
            error = stderr.decode("utf-8", errors="replace")
            if process.returncode != 0:
                return process.returncode, output, error

            pages = []
            for candidate in temporary.glob("page-*.png"):
                match = _PAGE_FILE.fullmatch(candidate.name)
                if match is None:
                    raise ValueError(f"pdftoppm produced an unexpected page name: {candidate.name}")
                pages.append((int(match.group(1)), _real_file(candidate, "page image")))
            if not pages:
                raise ValueError("pdftoppm produced no page images")
            pages.sort(key=lambda item: item[0])

            workspace = office_file.parent
            installed = []
            for _, source in pages:
                destination = preview / source.name
                os.replace(source, destination)
                installed.append(destination.relative_to(workspace).as_posix())

        page_output = "".join(f"{path}\n" for path in installed)
        return 0, output + page_output, error


def _real_directory(path: Path, label: str) -> Path:
    path = Path(path)
    if not path.is_absolute() or path.is_symlink() or not path.is_dir() or path.resolve(strict=True) != path:
        raise ValueError(f"{label} must be canonical and non-symlinked: {path}")
    return path


def _real_file(path: Path, label: str) -> Path:
    path = Path(path)
    if not path.is_absolute() or path.is_symlink() or not path.is_file() or path.resolve(strict=True) != path:
        raise ValueError(f"{label} must be a canonical regular file: {path}")
    return path


def _copy_regular_file(source: Path, target: Path) -> None:
    descriptor = os.open(source, os.O_RDONLY | os.O_NOFOLLOW)
    details = os.fstat(descriptor)
    if not stat.S_ISREG(details.st_mode) or details.st_size > _MAX_OFFICE_BYTES:
        os.close(descriptor)
        raise ValueError("Office input must be a regular file no larger than 1 GiB")
    with os.fdopen(descriptor, "rb") as source_handle, target.open("xb") as target_handle:
        shutil.copyfileobj(source_handle, target_handle)


def _install_pdf(output_dir: Path, source: Path) -> None:
    """Write the PDF into output_dir through a descriptor of it: a temporary file opened without following
    links, then renamed over its name, which replaces a link there instead of writing through it."""
    output_fd = os.open(output_dir, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
    try:
        descriptor = os.open(
            ".taskgen-render.tmp", os.O_WRONLY | os.O_CREAT | os.O_TRUNC | os.O_NOFOLLOW, 0o600, dir_fd=output_fd
        )
        with source.open("rb") as source_handle, os.fdopen(descriptor, "wb") as target_handle:
            shutil.copyfileobj(source_handle, target_handle)
        os.replace(".taskgen-render.tmp", source.name, src_dir_fd=output_fd, dst_dir_fd=output_fd)
    finally:
        os.close(output_fd)


def _signal_process(process: subprocess.Popen[bytes] | None, requested_signal: signal.Signals) -> None:
    if process is None or process.poll() is not None:
        return
    try:
        os.killpg(process.pid, requested_signal)
    except ProcessLookupError:
        pass
