"""Word, Excel, and PowerPoint documents from Common Crawl, rendered to page-image sets.

A set is the first pages (up to six) of one crawled OOXML document -- templates, slide shows and
macro-enabled packages included -- rendered the way the generator renders its own files,
LibreOffice to PDF then PyMuPDF, kept under ``commoncrawl_data/<App>/<template>/`` with
``source.json`` and the file itself as ``original.<suffix>``. What a set is for is up to the route
reading it: taskgen.synth_doc.style_reference picks one set per initial document and reads only the PNGs;
taskgen.real_doc.fetch_real_docs reads ``original.<suffix>`` instead of fetching the file again.

Records come from the crawl's columnar index, read as Parquet over HTTPS (no AWS account). Index
files are sorted by SURT key, so files and row groups are visited in random order -- a few Office
records per row group, at most one per site -- and WARC locations are read only for row groups
holding a candidate. Candidates are cached under ``--cache-dir``, and outcomes that follow from
the document alone go to a ledger there: a rerun reads no index twice and downloads no settled
record again. The crawl host throttles, so requests retry with backoff.

A document becomes a set only if it renders a non-blank page and the kept pages' text carries no
instruction-like phrase and, unless ``--keep-contact-details``, no email, phone or ID number (the
text layer only is checked). Its site must be under ``--max-per-domain`` sets, its first page
must not near-duplicate a set already present, and ``--min-colorful`` can narrow it further.

    python -m taskgen.core.crawl_commoncrawl --count 50
    python -m taskgen.core.crawl_commoncrawl --count 20 --apps PPT

``--count`` includes sets from earlier runs under the output root, so an interrupted run resumes
by starting it again.
"""

import argparse
import collections
import functools
import gzip
import hashlib
import io
import json
import multiprocessing
import random
import re
import shutil
import sys
import time
import zipfile
from concurrent.futures import FIRST_COMPLETED, ProcessPoolExecutor, ThreadPoolExecutor, wait
from datetime import datetime, timezone
from pathlib import Path

import pyarrow as pa
import pyarrow.compute as pc
import pyarrow.parquet as pq
from fsspec.parquet import open_parquet_file

from .office.commoncrawl_data import DEFAULT_CC_DATA_ROOT
from .office.renderer import render_office_file

APPS = ("Word", "Excel", "PPT")
DATA_URL = "https://ds5q9oxwqwsfj.cloudfront.net/"
COLLINFO_URL = "https://index.commoncrawl.org/collinfo.json"
DEFAULT_CACHE_DIR = Path(__file__).resolve().parents[2] / ".runtime" / "taskgen" / "commoncrawl_cache"

MIME_TYPES = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ("Word", ".docx"),
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template": ("Word", ".dotx"),
    "application/vnd.ms-word.document.macroenabled.12": ("Word", ".docm"),
    "application/vnd.ms-word.template.macroenabled.12": ("Word", ".dotm"),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ("Excel", ".xlsx"),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template": ("Excel", ".xltx"),
    "application/vnd.ms-excel.sheet.macroenabled.12": ("Excel", ".xlsm"),
    "application/vnd.ms-excel.template.macroenabled.12": ("Excel", ".xltm"),
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": ("PPT", ".pptx"),
    "application/vnd.openxmlformats-officedocument.presentationml.template": ("PPT", ".potx"),
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow": ("PPT", ".ppsx"),
    "application/vnd.ms-powerpoint.presentation.macroenabled.12": ("PPT", ".pptm"),
    "application/vnd.ms-powerpoint.slideshow.macroenabled.12": ("PPT", ".ppsm"),
}
OOXML_MAIN_PARTS = {"Word": "word/document.xml", "Excel": "xl/workbook.xml", "PPT": "ppt/presentation.xml"}
MAX_OOXML_EXPANDED_BYTES = 256 * 1024 * 1024

CONTACT_DETAILS = (
    re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)*\.[a-z]{2,}", re.IGNORECASE),
    re.compile(
        r"(?:\btel|\bphone|\bmobile|\bcell|\bfax|电话|手机)\w*\s*[.:：]?\s*\+?[\d(][\d\s().-]{6,}\d", re.IGNORECASE
    ),
    re.compile(r"\b[A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){3,7}(?: ?[A-Z0-9]{1,3})?\b"),
    re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)"),
    re.compile(r"(?<!\d)\d{6}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)"),
    re.compile(r"(?<!\d)\d{3}-\d{2}-\d{4}(?!\d)"),
)

PHONE_NUMBER = re.compile(
    r"(?<![\w.,/])(?:\+\d{1,3}[ .-]?)?(?:\(\d{1,4}\)[ .-]?)?\d{1,4}(?:[ .-]\d{1,4}){1,5}(?![\w,/]|\.\d)"
)
PHONE_DIGITS = range(9, 16)

INSTRUCTION_TEXT = re.compile(
    r"\b(?:ignore|disregard|forget)\s+(?:all\s+|any\s+)?(?:the\s+|your\s+)?"
    r"(?:previous|prior|above|earlier)\s+(?:instructions?|prompts?|messages?|context)"
    r"|\bsystem\s+prompt\b"
    r"|\b(?:you\s+are\s+now|act\s+as)\s+(?:an?\s+)?(?:ai|llm|chatgpt|language\s+model|assistant)\b"
    r"|忽略(?:之前|以上|上述|前面)(?:的)?(?:所有)?(?:指令|指示|提示)",
    re.IGNORECASE,
)

MAX_PAGES, RENDER_DPI, RENDER_TIMEOUT_SECONDS = 6, 150, 120
MIN_TEXT_CHARACTERS = 40
NEAR_DUPLICATE_BITS = 4
COLORFUL_CHROMA = 48
READ_ATTEMPT_SECONDS = 240

ROW_GROUP_OFFICE_RECORDS = 32
INDEX_SCAN_COLUMNS = ["content_mime_detected", "fetch_status", "content_truncated"]
INDEX_RECORD_COLUMNS = [
    "url_host_name",
    "url_host_registered_domain",
    "warc_filename",
    "warc_record_offset",
    "warc_record_length",
]
INDEX_FOOTER_BYTES = 1 << 16

HTTP_ATTEMPTS, HTTP_CONNECT_TIMEOUT, HTTP_READ_TIMEOUT, HTTP_TOTAL_TIMEOUT = 6, 15, 60, 300
USER_AGENT = "taskgen.core.crawl_commoncrawl (research; reads Common Crawl by byte range)"

SETTLED_STATUSES = {"accepted", "invalid_record", "invalid_package", "blank", "too_little_text", "instruction_text"}


# --------------------------------------------------------------------------------------------
# Helpers


def _fs_client_kwargs():
    """aiohttp.ClientSession kwargs for Common Crawl reads: timeouts on every stage -- ``connect`` included, or a
    drained connection pool waits forever -- and the environment's proxy variables, which aiohttp reads only when asked."""
    import aiohttp

    return {
        "timeout": aiohttp.ClientTimeout(
            total=HTTP_TOTAL_TIMEOUT,
            connect=HTTP_CONNECT_TIMEOUT,
            sock_connect=HTTP_CONNECT_TIMEOUT,
            sock_read=HTTP_READ_TIMEOUT,
        ),
        "trust_env": True,
    }


def new_fs():
    """A fsspec filesystem over HTTPS: a Parquet read fetches just the byte ranges it needs, side by side."""
    from fsspec.implementations.http import HTTPFileSystem

    class RaisingHTTPFileSystem(HTTPFileSystem):
        async def _cat_ranges(self, *args, on_error="raise", **kwargs):
            return await super()._cat_ranges(*args, on_error=on_error, **kwargs)

    return RaisingHTTPFileSystem(headers={"User-Agent": USER_AGENT}, client_kwargs=_fs_client_kwargs())


fs = functools.cache(new_fs)


def bounded(read):
    """``read()`` on a thread of its own, capped at READ_ATTEMPT_SECONDS. A capped-out attempt's session is left
    to die with the thread rather than handed back to the caller's connection pool."""
    pool = ThreadPoolExecutor(1)
    try:
        return pool.submit(read).result(timeout=READ_ATTEMPT_SECONDS)
    finally:
        pool.shutdown(wait=False, cancel_futures=True)


def retrying(read):
    """``read()``, retried with backoff on throttling (HTTP 429/5xx), dropped connections and stalls."""
    import aiohttp

    for attempt in range(HTTP_ATTEMPTS):
        try:
            return read()
        except (aiohttp.ClientError, TimeoutError):
            if attempt == HTTP_ATTEMPTS - 1:
                raise
            time.sleep(min(60, 2**attempt) * random.uniform(0.5, 1.5))


def index_columns(path, row_group, columns):
    """Some columns of one row group of an index file. Each attempt gets a fresh session, so one the proxy
    stalls is abandoned whole instead of leaking its connections into the next try."""

    def read():
        return pq.ParquetFile(
            open_parquet_file(
                DATA_URL + path,
                fs=new_fs(),
                columns=columns,
                row_groups=[row_group],
                engine="pyarrow",
                footer_sample_size=INDEX_FOOTER_BYTES,
            )
        ).read_row_group(row_group, columns=columns)

    return retrying(lambda: bounded(read))


def parse_warc_record(data):
    """The target URL and HTTP payload of one gzipped WARC response record; ValueError for anything else."""
    try:
        record = gzip.decompress(data)
    except (OSError, EOFError) as error:
        raise ValueError(f"not a gzipped WARC record: {error}") from error

    head, separator, rest = record.partition(b"\r\n\r\n")
    if not separator:
        raise ValueError("WARC header is not terminated")

    fields = {}
    for line in head.split(b"\r\n")[1:]:
        name, colon, value = line.partition(b":")
        if colon:
            fields[name.strip().decode("latin-1").lower()] = value.strip().decode("utf-8", "replace")
    if fields.get("warc-type") != "response":
        raise ValueError(f"not a response record: {fields.get('warc-type')!r}")

    http_head, separator, payload = rest[: int(fields.get("content-length", len(rest)))].partition(b"\r\n\r\n")
    status_line = http_head.split(b"\r\n", 1)[0].split()
    if not separator or len(status_line) < 2 or status_line[1] != b"200":
        raise ValueError("not a whole HTTP 200 response")
    return fields.get("warc-target-uri", ""), payload


def ooxml_opens(payload, app):
    """Whether a package is a whole zip holding the app's main part, at a sane expanded size."""
    try:
        parts = zipfile.ZipFile(io.BytesIO(payload)).infolist()
    except (zipfile.BadZipFile, ValueError, OSError):
        return False
    names = {part.filename for part in parts}
    return (
        "[Content_Types].xml" in names
        and OOXML_MAIN_PARTS[app] in names
        and sum(part.file_size for part in parts) <= MAX_OOXML_EXPANDED_BYTES
    )


def contact_details(text):
    found = [match.group(0) for pattern in CONTACT_DETAILS for match in pattern.finditer(text)]
    return found + [
        match.group(0)
        for match in PHONE_NUMBER.finditer(text)
        if sum(c.isdigit() for c in match.group(0)) in PHONE_DIGITS
    ]


def difference_hash(image):
    """A 64-bit difference hash: whether each pixel of a 9x8 thumbnail is brighter than the next."""
    from PIL import Image

    pixels = image.convert("L").resize((9, 8), Image.Resampling.LANCZOS).tobytes()
    return int(
        "".join(
            "1" if pixels[row * 9 + column] > pixels[row * 9 + column + 1] else "0"
            for row in range(8)
            for column in range(8)
        ),
        2,
    )


def colorful_ratio(image):
    """The share of pixels whose colour channels spread by more than ``COLORFUL_CHROMA``."""
    from PIL import ImageChops

    rgb = image.convert("RGB")
    rgb.thumbnail((256, 256))
    red, green, blue = rgb.split()
    spread = ImageChops.subtract(
        ImageChops.lighter(ImageChops.lighter(red, green), blue), ImageChops.darker(ImageChops.darker(red, green), blue)
    )
    return sum(spread.histogram()[COLORFUL_CHROMA + 1 :]) / max(1, rgb.width * rgb.height)


def crop_to_content(path, margin=32):
    """Crop a page image to what is drawn on it, keeping ``margin`` pixels of white around it."""
    from PIL import Image, ImageChops

    page = Image.open(path).convert("RGB")
    box = ImageChops.difference(page, Image.new("RGB", page.size, "white")).getbbox()
    if box is not None:
        left, top, right, bottom = box
        page.crop(
            (
                max(0, left - margin),
                max(0, top - margin),
                min(page.width, right + margin),
                min(page.height, bottom + margin),
            )
        ).save(path)


def screen(record, staging_root, keep_contact_details, min_colorful):
    """Download one record and, if it passes every check, stage its pages as a set under ``staging_root/<sha1>/set``.

    Runs in a worker process: LibreOffice and rasterizing are the slow part, and PyMuPDF is not safe to share between
    threads. Returns the status and, once the payload is read, its app, sha1 digest, provenance and staged set.
    """
    import fitz
    from PIL import Image

    start = record["warc_record_offset"]
    body = retrying(
        lambda: bounded(
            lambda: new_fs().cat_file(
                DATA_URL + record["warc_filename"], start=start, end=start + record["warc_record_length"]
            )
        )
    )
    try:
        url, payload = parse_warc_record(body)
    except ValueError:
        return {"status": "invalid_record"}

    digest = hashlib.sha1(payload).hexdigest()
    workspace, render_dir = staging_root / digest, staging_root / digest / "render"
    if workspace.exists():  # the same file under another URL, being screened right now
        return {"status": "duplicate"}
    workspace.mkdir(parents=True)

    provenance = {
        "source": "commoncrawl",
        "url": url,
        "crawl": record["crawl"],
        "warc_filename": record["warc_filename"],
        "warc_record_offset": start,
        "warc_record_length": record["warc_record_length"],
        "mime_detected": record["mime"],
        "registered_domain": record["domain"],
        "sha1": digest,
    }
    out = lambda status, app=None, staged=None, original=None: {
        "status": status,
        "app": app,
        "digest": digest,
        "provenance": provenance,
        "staged": staged,
        "original": original,
    }

    # Render through LibreOffice to PDF, the way the generator's files render.
    app, suffix = MIME_TYPES[record["mime"]]
    if not ooxml_opens(payload, app):
        return out("invalid_package", app)
    original_path = workspace / f"source{suffix}"
    original_path.write_bytes(payload)
    manifest = render_office_file(
        original_path, render_dir, timeout_seconds=RENDER_TIMEOUT_SECONDS, dpi=RENDER_DPI, max_pages=MAX_PAGES
    )
    provenance["rendered_with"] = "libreoffice"

    # Check the kept pages and their text.
    kept = [page for page in manifest["pages"] if not page["blank_candidate"]]
    if not kept:
        return out("blank", app)
    with fitz.open(render_dir / "source.pdf") as document:
        text = "\n".join(document[page["page"] - 1].get_text() for page in kept)
    if len(re.sub(r"\s", "", text)) < MIN_TEXT_CHARACTERS:
        return out("too_little_text", app)
    if INSTRUCTION_TEXT.search(text):
        return out("instruction_text", app)
    if not keep_contact_details and contact_details(text):
        return out("contact_details", app)

    # Stage the pages as a set.
    set_dir = workspace / "set"
    set_dir.mkdir()
    pages = []

    for number, page in enumerate(kept, start=1):
        target = set_dir / f"{number:02d}.png"
        shutil.move(render_dir / page["file"], target)
        if (
            app == "Excel"
        ):  # a sheet prints at its own size in the corner of a page; the paper around it is not part of its look
            crop_to_content(target)
        image = Image.open(target)
        pages.append(
            {
                "file": target.name,
                "source_page": page["page"],
                "ink_ratio": page["ink_ratio"],
                "colorful_ratio": round(colorful_ratio(image), 4),
                "dhash": f"{difference_hash(image):016x}",
            }
        )

    if sum(page["colorful_ratio"] for page in pages) / len(pages) < min_colorful:
        return out("plain", app)
    provenance["pages"] = pages
    return out("accepted", app, staged=set_dir, original=original_path)


# --------------------------------------------------------------------------------------------
# The run


if __name__ == "__main__":
    from PIL import Image

    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument(
        "--count",
        type=int,
        default=50,
        help="Common Crawl sets each app should have under the output root, earlier runs included",
    )
    parser.add_argument("--apps", nargs="+", choices=APPS, default=list(APPS))
    parser.add_argument(
        "--crawl", action="append", help="read only this crawl, e.g. CC-MAIN-2026-39; default every crawl, newest first"
    )
    parser.add_argument(
        "--keep-contact-details",
        action="store_true",
        help="keep documents whose kept pages show emails, phone or ID numbers",
    )
    parser.add_argument(
        "--min-colorful",
        type=float,
        default=0.0,
        help="minimum mean share of colourful pixels per page, e.g. 0.02 to drop plain black-on-white documents",
    )
    parser.add_argument("--max-per-domain", type=int, default=2)
    parser.add_argument(
        "--workers",
        type=int,
        default=32,
        help="records screened at once; data.commoncrawl.org throttles, so more mostly adds retries",
    )
    parser.add_argument("--output-root", type=Path, default=DEFAULT_CC_DATA_ROOT)
    parser.add_argument("--cache-dir", type=Path, default=DEFAULT_CACHE_DIR)
    args = parser.parse_args()

    output_root, cache_dir = args.output_root.resolve(), args.cache_dir.resolve()
    staging_root, ledger_path = cache_dir / "staging", cache_dir / "ledger.jsonl"

    # 1. The sets already present. Common Crawl sets under the output root count toward their app's quota and their
    #    site's cap; the first page of every set, hand-collected ones included, is a layout a new set must not repeat.
    sets, domains, template_ids, hashes = collections.Counter(), collections.Counter(), set(), []
    roots = [output_root] if output_root == DEFAULT_CC_DATA_ROOT else [output_root, DEFAULT_CC_DATA_ROOT]
    for template in [
        template for root in roots for app in APPS for template in sorted((root / app).glob("*")) if template.is_dir()
    ]:
        source = (
            json.loads((template / "source.json").read_text(encoding="utf-8"))
            if (template / "source.json").is_file()
            else {}
        )
        template_ids.add(template.name)
        if template.parent.parent == output_root and source.get("source") == "commoncrawl":
            sets[template.parent.name] += 1
            domains[source.get("registered_domain", "")] += 1
        pages = source.get("pages") or []
        if pages and pages[0].get("dhash"):
            hashes.append(int(pages[0]["dhash"], 16))
        elif pngs := sorted(template.glob("*.png")):
            hashes.append(difference_hash(Image.open(pngs[0])))

    open_apps = [app for app in args.apps if sets[app] < args.count]
    print(
        "existing sets:",
        {app: sets[app] for app in args.apps},
        "| quota",
        args.count,
        "| output",
        output_root,
        flush=True,
    )
    if not open_apps:
        sys.exit(0)

    # 2. Records past runs settled by their content alone; this run does not download them again.
    ledger = (
        [json.loads(line) for line in ledger_path.read_text(encoding="utf-8").splitlines()]
        if ledger_path.is_file()
        else []
    )
    settled = {entry["key"] for entry in ledger if entry["status"] in SETTLED_STATUSES}

    # 3. The crawls to read, newest first, and each crawl's index files in random order.
    crawls = args.crawl or [
        entry["id"]
        for entry in json.loads(retrying(lambda: bounded(lambda: new_fs().cat_file(COLLINFO_URL))))
        if re.fullmatch(r"CC-MAIN-\d{4}-\d{2}", entry["id"])
    ]

    index_files = []
    for crawl in crawls:
        (cache_dir / "index" / crawl).mkdir(parents=True, exist_ok=True)
        paths_file = cache_dir / "index" / crawl / "paths.txt"
        if not paths_file.is_file():
            paths_file.write_bytes(
                gzip.decompress(
                    retrying(
                        lambda c=crawl: bounded(
                            lambda c=c: new_fs().cat_file(f"{DATA_URL}crawl-data/{c}/cc-index-table.paths.gz")
                        )
                    )
                )
            )
        paths = [line for line in paths_file.read_text().split() if "/subset=warc/" in line]
        index_files += [(crawl, path) for path in random.sample(paths, len(paths))]
    print(
        "crawls:",
        crawls[0],
        f"and {len(crawls) - 1} older" if len(crawls) > 1 else "",
        "|",
        len(index_files),
        "index files",
        flush=True,
    )

    # 4. Read the index one row group at a time. Each row group contributes a few records, which are screened side by
    #    side with those of the row groups before it: the next row group is read once fewer than 2 * --workers records
    #    are in flight, so a stalled download holds up one worker rather than all of them. A set that passes is kept
    #    unless its quota, its site or its layout was used up meanwhile.
    shutil.rmtree(staging_root, ignore_errors=True)
    staging_root.mkdir(parents=True)
    pool = ProcessPoolExecutor(args.workers, mp_context=multiprocessing.get_context("spawn"))
    tally, in_flight = collections.Counter(), {}

    def collect(futures):
        """Keep each finished record's set if it passes, and settle the record in the ledger."""
        global open_apps
        for future in futures:
            if not open_apps:
                break
            record = in_flight.pop(future)
            try:
                result = future.result()
            except Exception as error:  # a download that kept failing, or a document LibreOffice could not render
                print("failed |", record["key"], "|", type(error).__name__, str(error)[:200], flush=True)
                result = {"status": "failed"}

            status, app, digest, provenance = (
                result["status"],
                result.get("app"),
                result.get("digest"),
                result.get("provenance"),
            )
            if status == "accepted":
                template_id, first_page = f"cc-{digest[:12]}", int(provenance["pages"][0]["dhash"], 16)
                if app not in open_apps:
                    status = "quota_full"
                elif domains[record["domain"]] >= args.max_per_domain:
                    status = "domain_cap"
                elif template_id in template_ids:
                    status = "duplicate"
                elif any((first_page ^ known).bit_count() <= NEAR_DUPLICATE_BITS for known in hashes):
                    status = "near_duplicate"
                else:
                    target = output_root / app / template_id
                    target.parent.mkdir(parents=True, exist_ok=True)
                    shutil.move(result["staged"], target)
                    if result.get(
                        "original"
                    ):  # the file itself, for taskgen.real_doc.fetch_real_docs to read without refetching
                        shutil.move(result["original"], target / f"original{result['original'].suffix}")
                    provenance = {
                        "template_id": f"{app}/{template_id}",
                        **provenance,
                        "added_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
                    }
                    (target / "source.json").write_text(
                        json.dumps(provenance, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
                    )

                    sets[app] += 1
                    domains[record["domain"]] += 1
                    template_ids.add(template_id)
                    hashes.append(first_page)
                    open_apps = [a for a in args.apps if sets[a] < args.count]
                    print(
                        f"added {app}/{template_id} |",
                        {a: sets[a] for a in args.apps},
                        "|",
                        provenance["url"],
                        flush=True,
                    )

            if digest:
                shutil.rmtree(staging_root / digest, ignore_errors=True)
            if status in SETTLED_STATUSES:
                settled.add(record["key"])
                with ledger_path.open("a", encoding="utf-8") as ledger_file:
                    ledger_file.write(json.dumps({"key": record["key"], "status": status}) + "\n")
            tally[status] += 1

    for crawl, path in index_files:
        if not open_apps:
            break

        stem = Path(path).stem
        count_file = cache_dir / "index" / crawl / f"{stem}.row_groups.txt"
        if not count_file.is_file():
            try:
                count_file.write_text(
                    str(
                        retrying(
                            lambda p=path: bounded(
                                lambda p=p: (
                                    pq.ParquetFile(
                                        new_fs().open(DATA_URL + p, block_size=INDEX_FOOTER_BYTES)
                                    ).metadata.num_row_groups
                                )
                            )
                        )
                    )
                )
            except Exception as error:  # an index file the proxy never serves: leave it uncached and move on
                print("unreadable index |", path, "|", type(error).__name__, flush=True)
                continue
        row_group_count = int(count_file.read_text())
        for row_group in random.sample(range(row_group_count), row_group_count):
            if not open_apps:
                break

            # 4a. The row group's Office records: fetched, not truncated, of a wanted MIME type. Cached.
            records_file = cache_dir / "index" / crawl / f"{stem}.rg{row_group}.json.gz"
            if records_file.is_file():
                records = json.loads(gzip.decompress(records_file.read_bytes()))
            else:
                try:
                    scan = index_columns(path, row_group, INDEX_SCAN_COLUMNS)
                    wanted = pc.and_(pc.equal(scan["fetch_status"], 200), pc.is_null(scan["content_truncated"]))
                    wanted = pc.and_(
                        wanted, pc.is_in(scan["content_mime_detected"], value_set=pa.array(list(MIME_TYPES)))
                    )
                    rows = pc.indices_nonzero(pc.fill_null(wanted, False))
                    located = (
                        index_columns(path, row_group, INDEX_RECORD_COLUMNS).take(rows).to_pylist() if len(rows) else []
                    )
                    mimes = scan["content_mime_detected"].take(rows).to_pylist()
                    records = [
                        {
                            "crawl": crawl,
                            "warc_filename": row["warc_filename"],
                            "warc_record_offset": row["warc_record_offset"],
                            "warc_record_length": row["warc_record_length"],
                            "mime": mime,
                            "domain": row["url_host_registered_domain"] or row["url_host_name"],
                        }
                        for row, mime in zip(located, mimes, strict=True)
                    ]
                    records_file.write_bytes(gzip.compress(json.dumps(records).encode("utf-8")))
                except Exception as error:  # a row group the proxy never serves: uncached, retried next run
                    print("unreadable row group |", path, "rg" + str(row_group), "|", type(error).__name__, flush=True)
                    continue
            records = [record for record in records if record["mime"] in MIME_TYPES]
            for record in records:
                record["key"], record["app"] = (
                    f"{record['warc_filename']}@{record['warc_record_offset']}",
                    MIME_TYPES[record["mime"]][0],
                )

            # 4b. Its share: up to ROW_GROUP_OFFICE_RECORDS Office files of each open app,
            #     at most one per site, from sites under their cap and records no past run settled.
            eligible = [
                record
                for record in records
                if record["key"] not in settled and domains[record["domain"]] < args.max_per_domain
            ]
            random.shuffle(eligible)
            one_per_site = list({(record["app"], record["domain"]): record for record in eligible}.values())
            chosen = [
                record
                for app in open_apps
                for record in [r for r in one_per_site if r["app"] == app][:ROW_GROUP_OFFICE_RECORDS]
            ]
            print(
                f"index {crawl} {stem[:10]} rg{row_group} |",
                dict(collections.Counter(record["app"] for record in records)),
                "| chose",
                len(chosen),
                flush=True,
            )

            # 4c. Screen them beside the records still in flight, waiting only while the workers have enough queued.
            for record in chosen:
                in_flight[pool.submit(screen, record, staging_root, args.keep_contact_details, args.min_colorful)] = (
                    record
                )
            while open_apps and len(in_flight) >= 2 * args.workers:
                collect(wait(in_flight, return_when=FIRST_COMPLETED).done)
            print(
                "screened",
                sum(tally.values()),
                "| in flight",
                len(in_flight),
                "|",
                dict(tally.most_common()),
                flush=True,
            )

    # 4d. The index has run out, or every quota is met: screen what is still in flight, if anything is still wanted.
    while open_apps and in_flight:
        collect(wait(in_flight, return_when=FIRST_COMPLETED).done)

    pool.shutdown(wait=True, cancel_futures=True)
    shutil.rmtree(staging_root, ignore_errors=True)
    print(
        "done |",
        {app: sets[app] for app in args.apps},
        "| screened",
        sum(tally.values()),
        "|",
        dict(tally.most_common()),
        flush=True,
    )
    if open_apps:
        print("quota not reached: every row group of", ",".join(crawls), "has been read", flush=True)
        sys.exit(1)
