"""LibreOffice on the host: the same-format resave, and the render to PDF and page images.

The output directories are in a Generator's workspace, which the Generator can write between turns, so a
link planted where an output goes is refused rather than written through.
"""

from __future__ import annotations

import logging
import os
import shlex
import shutil
import signal
import subprocess
import tempfile
import time
from pathlib import Path
from typing import Any

HOST_LIBREOFFICE_ENVIRONMENT = {"SAL_DISABLE_OPENCL": "1"}
_LOGGER = logging.getLogger("taskgen.core")
_ROUND_TRIP_FILTERS = {
    ".docx": "docx:MS Word 2007 XML",
    ".pptx": "pptx:Impress MS PowerPoint 2007 XML",
    ".xlsx": "xlsx:Calc MS Excel 2007 XML",
}


class LibreOfficeConversionError(RuntimeError):
    """LibreOffice could not convert the supplied Office artifact."""


def render_office_file(
    office_path: Path,
    output_dir: Path,
    *,
    timeout_seconds: int = 180,
    dpi: int = 144,
    max_pages: int | None = None,
    logger: logging.Logger | None = None,
) -> dict[str, Any]:
    pdf_path = convert_office_file_to_pdf(office_path, output_dir, timeout_seconds=timeout_seconds, logger=logger)
    return rasterize_office_pdf(pdf_path, dpi=dpi, max_pages=max_pages)


def convert_office_file_to_pdf(
    office_path: Path, output_dir: Path, *, timeout_seconds: int = 180, logger: logging.Logger | None = None
) -> Path:
    """LibreOffice's PDF of an Office file, written to ``output_dir``: the first half of a render, without the page images."""
    _ensure_output_directory(output_dir)
    pdf_path = output_dir / f"{office_path.stem}.pdf"
    if pdf_path.is_symlink() or (pdf_path.exists() and not pdf_path.is_file()):
        raise RuntimeError(f"Rendered PDF target is not a regular file: {pdf_path}")

    stdout, stderr = _convert_with_libreoffice(
        office_path, output_dir, convert_to="pdf", action="rendering", timeout_seconds=timeout_seconds, logger=logger
    )
    if not pdf_path.is_file():
        raise RuntimeError(
            f"LibreOffice reported success but produced no PDF: stdout={stdout.strip()!r} stderr={stderr.strip()!r}"
        )
    return pdf_path


def resave_office_file_in_place(
    office_path: Path, *, timeout_seconds: int = 180, logger: logging.Logger | None = None
) -> dict[str, Any]:
    """Replace an Office file with LibreOffice's same-format output."""
    if office_path.is_symlink() or not office_path.is_file():
        raise LibreOfficeConversionError(f"LibreOffice resave source is not a regular file: {office_path}")

    filter_name = _ROUND_TRIP_FILTERS[office_path.suffix.casefold()]
    with tempfile.TemporaryDirectory(prefix=".taskgen-libreoffice-resave-", dir=office_path.parent) as directory:
        stdout, stderr = _convert_with_libreoffice(
            office_path,
            Path(directory),
            convert_to=filter_name,
            action="save round-trip",
            timeout_seconds=timeout_seconds,
            logger=logger,
        )
        resaved = Path(directory) / office_path.name
        if not resaved.is_file():
            raise LibreOfficeConversionError(
                f"LibreOffice reported success but produced no resaved file: "
                f"stdout={stdout.strip()!r} stderr={stderr.strip()!r}"
            )
        os.replace(resaved, office_path)

    return {"file": office_path.name, "filter": filter_name, "replaced": True}


def rasterize_office_pdf(pdf_path: Path, *, dpi: int = 144, max_pages: int | None = None) -> dict[str, Any]:
    """Rasterize a PDF's pages, the first ``max_pages`` if given, into the directory beside it; stale pages of an
    earlier render are removed. Each page lands as page-NNN.png, measured for size and whether it looks blank:
    almost no ink and almost no contrast."""
    import fitz
    from PIL import Image, ImageStat

    output_dir = pdf_path.parent
    with tempfile.TemporaryDirectory(prefix=".taskgen-rasterize-", dir=output_dir) as directory:
        temp_dir = Path(directory)
        pages = []
        with fitz.open(pdf_path) as document:
            for index, page in enumerate(document, start=1):
                if max_pages is not None and index > max_pages:
                    break
                image_name = f"page-{index:03d}.png"
                page.get_pixmap(dpi=dpi, alpha=False).save(temp_dir / image_name)
                with Image.open(temp_dir / image_name) as image:
                    grayscale = image.convert("L")
                    ink_ratio = sum(grayscale.histogram()[:248]) / max(1, image.width * image.height)
                    standard_deviation = float(ImageStat.Stat(grayscale).stddev[0])
                    pages.append(
                        {
                            "page": index,
                            "file": image_name,
                            "width": image.width,
                            "height": image.height,
                            "ink_ratio": round(ink_ratio, 6),
                            "luminance_stddev": round(standard_deviation, 3),
                            "blank_candidate": ink_ratio < 0.001 and standard_deviation < 1.0,
                        }
                    )
        for page in pages:
            os.replace(temp_dir / page["file"], output_dir / page["file"])

    for candidate in output_dir.glob("page-*.png"):
        if candidate.name not in {page["file"] for page in pages}:
            candidate.unlink()

    errors = (
        ["Office render produced no pages."]
        if not pages
        else ["Every rendered page appears blank or near-blank."]
        if all(page["blank_candidate"] for page in pages)
        else []
    )
    errors += [
        f"Rendered page {page['page']} has invalid dimensions."
        for page in pages
        if page["width"] < 200 or page["height"] < 200
    ]
    return {"pdf_file": pdf_path.name, "page_count": len(pages), "dpi": dpi, "pages": pages, "errors": errors}


def _ensure_output_directory(path: Path) -> None:
    if path.is_symlink() or (path.exists() and not path.is_dir()):
        raise RuntimeError(f"Render output must be a regular directory: {path}")
    path.mkdir(parents=True, exist_ok=True)


def _convert_with_libreoffice(
    office_path: Path,
    output_dir: Path,
    *,
    convert_to: str,
    action: str,
    timeout_seconds: int,
    logger: logging.Logger | None = None,
) -> tuple[str, str]:
    """One headless ``soffice --convert-to`` with a profile of its own, removed afterwards: its (stdout, stderr).

    soffice runs in a session of its own, so a timeout kills the whole group: soffice.bin is a child of the
    oosplash process started here, and would outlive a kill of that process alone. A file LibreOffice cannot
    convert in time is a file to repair, so the timeout is a LibreOfficeConversionError too. Conda's
    ``LD_LIBRARY_PATH`` can shadow LibreOffice's bundled libraries and make ``soffice.bin`` fail to locate
    ``libreglo.so``, so the child environment drops only that loader override, adds
    :data:`HOST_LIBREOFFICE_ENVIRONMENT`, and preserves every other inherited variable.
    """
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice is None:
        raise RuntimeError("LibreOffice soffice executable was not found")

    log = logger or _LOGGER
    profile_dir = output_dir / ".libreoffice-profile"
    _ensure_output_directory(profile_dir)
    command = [
        soffice,
        f"-env:UserInstallation=file://{profile_dir.resolve()}",
        "--headless",
        "--norestore",
        "--nofirststartwizard",
        "--convert-to",
        convert_to,
        "--outdir",
        str(output_dir),
        str(office_path),
    ]

    started = time.monotonic()
    log.debug(
        "LibreOffice %s started | file=%s | output=%s | timeout=%ss | command=%s",
        action,
        office_path,
        output_dir,
        timeout_seconds,
        shlex.join(command),
    )
    try:
        environment = {
            name: value for name, value in os.environ.items() if name != "LD_LIBRARY_PATH"
        } | HOST_LIBREOFFICE_ENVIRONMENT
        for variable, name in (("XDG_CACHE_HOME", "xdg-cache"), ("XDG_CONFIG_HOME", "xdg-config")):
            (profile_dir / name).mkdir(parents=True, exist_ok=True)
            environment[variable] = str((profile_dir / name).resolve())
        process = subprocess.Popen(
            command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=environment, start_new_session=True
        )
        try:
            stdout, stderr = process.communicate(timeout=timeout_seconds)
        except subprocess.TimeoutExpired:
            os.killpg(process.pid, signal.SIGKILL)
            process.communicate()
            log.debug(
                "LibreOffice %s timed out | file=%s | elapsed_ms=%s",
                action,
                office_path,
                round((time.monotonic() - started) * 1000),
            )
            raise LibreOfficeConversionError(
                f"LibreOffice {action} timed out after {timeout_seconds}s: {office_path.name}"
            ) from None
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)

    elapsed_ms = round((time.monotonic() - started) * 1000)
    if process.returncode != 0:
        detail = (stderr or stdout or f"exit code {process.returncode}").strip()
        log.debug(
            "LibreOffice %s failed | file=%s | elapsed_ms=%s | detail=%s", action, office_path, elapsed_ms, detail
        )
        raise LibreOfficeConversionError(f"LibreOffice {action} failed: {detail}")
    log.debug(
        "LibreOffice %s completed | file=%s | elapsed_ms=%s | stdout=%r | stderr=%r",
        action,
        office_path,
        elapsed_ms,
        stdout.strip(),
        stderr.strip(),
    )
    return stdout, stderr
