"""Run ``ppteval.run_benchmark`` with rendering hardened for a slow, proxied network.

    python patient_render.py <run_benchmark arguments>     # cwd: the PPT-Eval checkout

Online mode (``--conversion-mode online``, the default):

- ``ppteval.utils.powerpoint.convert_powerpoint_to_images`` is replaced by the state-driven
  version below: each round inspects the editor and takes whichever step of File > Export >
  Export to images comes next, so a click dropped while the editor is still loading -- which is
  where PPT-Eval's fixed sleeps lose it -- is made again instead of costing the render. One
  attempt is a fresh browser bounded by ``ATTEMPT``, the whole render by ``BUDGET``; a deck the
  editor refuses to open ``REFUSALS`` times in a row fails at once.
- ``OneDriveClient.upload_file``, ``get_edit_link`` and ``__init__`` are retried with backoff on
  dropped connections, which PPT-Eval's Graph session does not retry (it covers throttling and
  5xx only).
- With ``$PPTEVAL_RENDER_CACHE`` set, the exported zip is kept under the deck's sha256 and
  identical bytes -- from another run, slot or retry round, or the hydrated input ``score.py``
  seeds there -- are graded on those images without going online again.

Any other mode renders offline: ``CLIENT_ID`` is dropped so no OneDrive sign-in is attempted,
and ``SlideScreenshotGenerator._convert_pptx_to_pdf_libreoffice`` is replaced by ``_pptx_to_pdf``,
which runs each soffice call on a private user profile so concurrent conversions don't
interfere. The online patches then stay out of the way.

Everything else is ``ppteval.run_benchmark`` as checked out.
"""

from __future__ import annotations

import asyncio
import functools
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path
from typing import Optional

BUDGET = 900  # one render, across all attempts
ATTEMPT = 420  # one attempt: load, menus and export, in a fresh browser
DOWNLOAD = 300  # Export to images until the zip is saved
STEP = 10  # for the effect of one click
REFUSALS = 3  # attempts in a row PowerPoint Online can't open the deck, after which the render fails
GRAPH_TRIES = 5  # per OneDrive call, waiting 5, 10, 20, 40 s between them

FILE = "#FileMenuFlyoutLauncher"
EXPORT = '[data-unique-id="FileMenuExportSection"]'
IMAGES = '[data-unique-id="PptJewelDownloadAsImages"]'
DOWNLOAD_BUTTON = 'button[aria-label="Download"]'
DIALOG_TITLE = "Microsoft PowerPoint"
CANNOT_OPEN = "we can't open this presentation"


class Refused(RuntimeError):
    """PowerPoint Online says it can't open the presentation."""


async def convert_powerpoint_to_images(
    edit_link: str,
    download_dir: Optional[str] = None,
    headless: bool = True,
    verbose: bool = True,
    wait_timeout: int = 0,
    download_timeout: int = 0,
) -> Optional[str]:
    """Same contract as PPT-Eval's: the path of the downloaded zip of slide images, or None.

    ``wait_timeout`` and ``download_timeout`` are accepted for the signature and ignored; the
    waits here are bounded by this module's budgets instead.
    """
    from playwright.async_api import async_playwright

    download_dir = download_dir or os.path.join(os.getcwd(), "downloads")
    Path(download_dir).mkdir(parents=True, exist_ok=True)
    started = time.time()

    def log(message: str) -> None:
        if verbose:
            print(f"[PowerPoint Converter] [{time.time() - started:4.0f}s] {message}", flush=True)

    async with async_playwright() as playwright:
        attempt = refusals = 0
        while time.time() - started < BUDGET and refusals < REFUSALS:
            attempt += 1
            deadline = min(time.time() + ATTEMPT, started + BUDGET)
            browser = await playwright.chromium.launch(
                headless=headless,
                args=["--no-sandbox", "--disable-setuid-sandbox", "--disable-dev-shm-usage", "--disable-gpu"]
                if headless
                else [],
            )
            page = None
            try:
                context = await browser.new_context(
                    accept_downloads=True,
                    viewport={"width": 1920, "height": 1080},
                    user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
                    extra_http_headers={"Accept-Language": "en-US,en;q=0.5"},
                )
                page = await context.new_page()
                log(f"attempt {attempt}: opening {edit_link}")
                await page.goto(edit_link, wait_until="domcontentloaded", timeout=_left(deadline))
                frame = await _export(page, deadline, log)
                download_deadline = time.time() + DOWNLOAD
                async with page.expect_download(timeout=_left(download_deadline)) as info:
                    await frame.locator(DOWNLOAD_BUTTON).click(timeout=_left(download_deadline))
                download = await info.value
                path = os.path.join(download_dir, f"powerpoint_images_{uuid.uuid4().hex[:8]}.zip")
                await download.save_as(path)
                log(f"download completed: {path}")
                return path
            except Exception as e:
                log(f"attempt {attempt} failed: {str(e).splitlines()[0]}")
                refusals = refusals + 1 if isinstance(e, Refused) else 0
                if page is not None:
                    try:
                        await page.screenshot(path=os.path.join(download_dir, "debug_error.png"), timeout=30000)
                    except Exception:
                        pass
            finally:
                await browser.close()
    log(f"gave up after {attempt} attempt(s)" + (f", refused {refusals} times in a row" if refusals >= REFUSALS else ""))
    return None


async def _export(page, deadline: float, log):
    """File > Export > Export to images, one step per look, until Download is offered.

    Each round re-reads the editor state and takes the next step it shows: a click dropped while
    it was still loading -- Export to images included, which closes the menu without exporting --
    is made again. While the export dialog is up nothing is clicked, so a slow export is waited
    out rather than restarted. Returns the editor frame holding the Download button.
    """
    clicks = {"File": 0, "Export": 0, "Export to images": 0}
    loaded = False
    while True:
        if time.time() > deadline:
            raise TimeoutError(f"Download never offered; clicks {clicks}")
        frame = next((f for f in page.frames if "WacFrame" in (f.name or "")), None)
        if frame is None:
            await asyncio.sleep(2)
            continue
        try:
            if await frame.locator(DOWNLOAD_BUTTON).is_visible():
                log(f"export ready; clicks {clicks}")
                return frame
            if CANNOT_OPEN in (await frame.locator("body").inner_text(timeout=STEP * 1000)).lower():
                raise Refused("PowerPoint Online: can't open this presentation")
            if await frame.get_by_text(DIALOG_TITLE, exact=True).first.is_visible():
                await asyncio.sleep(2)  # the export dialog, still preparing the images
            elif await frame.locator(IMAGES).is_visible():
                await frame.locator(IMAGES).click(timeout=STEP * 1000)
                clicks["Export to images"] += 1
                await frame.locator(DOWNLOAD_BUTTON).wait_for(state="visible", timeout=3 * STEP * 1000)
            elif await frame.locator(EXPORT).is_visible():
                await frame.locator(EXPORT).click(timeout=STEP * 1000)
                clicks["Export"] += 1
                await frame.locator(IMAGES).wait_for(state="visible", timeout=STEP * 1000)
            elif await frame.locator(FILE).is_visible():
                if not loaded:
                    log("editor loaded")
                    loaded = True
                await frame.locator(FILE).click(timeout=STEP * 1000)
                clicks["File"] += 1
                await frame.locator(EXPORT).wait_for(state="visible", timeout=STEP * 1000)
            else:
                await asyncio.sleep(2)
        except RuntimeError:
            raise
        except Exception:
            # The step had no effect within STEP: look again and take whatever step is next then.
            pass


def _left(deadline: float) -> float:
    """Milliseconds until ``deadline``, at least one second."""
    return max(1.0, deadline - time.time()) * 1000


def _cached(generate, cache: Path):
    """``SlideScreenshotGenerator._generate_online_screenshots``, rendering a deck's bytes only once.

    A render that produced slide images is kept as ``<cache>/<sha256 of the deck>.zip``, the zip
    PowerPoint Online exported, and a deck with the same bytes later gets its screenshots from that
    zip, the way the generator makes them from a fresh download.
    """

    @functools.wraps(generate)
    def wrapper(self, pptx_path, output_dir=None):
        digest = hashlib.sha256(Path(pptx_path).read_bytes()).hexdigest()
        kept = cache / f"{digest}.zip"
        output_dir = output_dir or tempfile.mkdtemp(prefix="ppt_screenshots_")
        if kept.is_file():
            print(f"[render cache] {Path(pptx_path).name}: rendered before as {digest[:12]}", flush=True)
            return self._convert_zip_to_screenshots(str(kept), output_dir, pptx_path)
        screenshots = generate(self, pptx_path, output_dir)
        downloads = sorted(Path(output_dir).glob("powerpoint_images_*.zip"), key=lambda p: p.stat().st_mtime)
        if screenshots and downloads:
            # Written aside and renamed, so a process reading the cache meanwhile never sees half a zip.
            partial = kept.with_name(f"{kept.name}.{uuid.uuid4().hex[:8]}.partial")
            shutil.copyfile(downloads[-1], partial)
            os.replace(partial, kept)
        return screenshots

    return wrapper


def _pptx_to_pdf(self, pptx_path: str, output_dir: str, soffice_path: str) -> Optional[str]:
    """``soffice --convert-to pdf`` on a throwaway profile, so concurrent calls can't interfere."""
    profile = tempfile.mkdtemp(prefix="lo_profile_")
    try:
        result = subprocess.run(
            [
                soffice_path,
                f"-env:UserInstallation={Path(profile).as_uri()}",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                output_dir,
                os.path.abspath(pptx_path),
            ],
            capture_output=True,
            text=True,
            timeout=300,
            # soffice probes OpenCL at startup, which holds a ~400 MiB CUDA context per process on
            # NVIDIA hosts; headless --convert-to renders CPU-only anyway.
            env={**os.environ, "SAL_DISABLE_OPENCL": "1"},
        )
        pdfs = [f for f in os.listdir(output_dir) if f.endswith(".pdf")]
        if result.returncode != 0 or not pdfs:
            print(f"LibreOffice conversion failed: {(result.stderr or 'no pdf produced').strip()}")
            return None
        return os.path.join(output_dir, pdfs[0])
    finally:
        shutil.rmtree(profile, ignore_errors=True)


def _retrying(method, what: str, errors: tuple[type[BaseException], ...]):
    """``method``, called again with backoff when it raises one of ``errors``."""

    @functools.wraps(method)
    def wrapper(*args, **kwargs):
        for attempt in range(1, GRAPH_TRIES + 1):
            try:
                return method(*args, **kwargs)
            except errors as e:
                if attempt == GRAPH_TRIES:
                    raise
                delay = 5 * 2 ** (attempt - 1)
                print(f"[OneDrive] {what} failed ({type(e).__name__}); try {attempt + 1} in {delay}s", flush=True)
                time.sleep(delay)

    return wrapper


if __name__ == "__main__":
    sys.path.insert(0, os.getcwd())
    import requests

    import ppteval.utils.powerpoint
    from ppteval.run_benchmark import main
    from ppteval.utils.onedrive import OneDriveClient
    from ppteval.verify.ppt.slide_screenshots_utils import SlideScreenshotGenerator

    mode = "online"
    for i, arg in enumerate(sys.argv):
        if arg == "--conversion-mode":
            mode = sys.argv[i + 1]
        elif arg.startswith("--conversion-mode="):
            mode = arg.split("=", 1)[1]
    if mode == "online":
        ppteval.utils.powerpoint.convert_powerpoint_to_images = convert_powerpoint_to_images
        if os.environ.get("PPTEVAL_RENDER_CACHE"):
            cache = Path(os.environ["PPTEVAL_RENDER_CACHE"])
            cache.mkdir(parents=True, exist_ok=True)
            SlideScreenshotGenerator._generate_online_screenshots = _cached(
                SlideScreenshotGenerator._generate_online_screenshots, cache
            )
        dropped = (requests.exceptions.ConnectionError, requests.exceptions.Timeout)  # ProxyError, SSLError among them
        OneDriveClient.upload_file = _retrying(OneDriveClient.upload_file, "upload", dropped)
        OneDriveClient.get_edit_link = _retrying(OneDriveClient.get_edit_link, "edit link", dropped)
        # Sign-in failing over a dropped connection can surface as any error, "re-authentication
        # required" included; a sign-in that is really expired just fails GRAPH_TRIES times.
        OneDriveClient.__init__ = _retrying(OneDriveClient.__init__, "sign-in", (Exception,))
    else:
        os.environ.pop("CLIENT_ID", None)
        SlideScreenshotGenerator._convert_pptx_to_pdf_libreoffice = _pptx_to_pdf
    sys.argv[0] = "ppteval.run_benchmark"
    main()
