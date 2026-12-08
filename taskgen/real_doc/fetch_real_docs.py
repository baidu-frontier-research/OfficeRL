"""Real Office files to generate tasks on: the originals behind the Common Crawl sets, fetched again and qualified.

A Common Crawl set keeps the file it was rendered from beside its page images, and its
``source.json`` records where the document sits in the crawl -- WARC file, offset and length -- and the
sha1 of its bytes, so an old set without the file is one byte-range read away. This reads the originals
of the Common Crawl sets, checks each is the file its set was rendered from, and decides whether it can be
the input file of a task:

1. **Normalized.** A template, slide show or macro-enabled package becomes the plain document of its app:
   its main part takes the plain document's content type, and its VBA project, the parts only a
   macro-enabled package may hold and every relationship to them are removed. python-docx and python-pptx
   refuse any other main content type, and a task's file is a .docx, .xlsx or .pptx. A workbook holding
   Excel 4 macro sheets is refused instead, since a macro-free workbook cannot hold them. The author, last
   editor, company and manager in docProps are cleared. Nothing else in the package changes.
2. **Screened.** No text anywhere in the package -- runs, cell strings, comments, notes, field codes,
   masters, docProps and external link targets -- carries an instruction-like phrase or, unless
   ``--keep-contact-details``, a contact detail: the crawl's checks, run over the whole package rather
   than the rendered first pages. The language of the document's own text (its body, slides, sheets,
   notes, charts and diagrams, not its masters' prompt text) is one of ``--languages`` (English by default).
3. **Qualified.** Its construction library opens it, it holds enough content to ask edits of, it is within
   the size caps, LibreOffice renders it to PDF and saves it in its own format again -- every task is
   verified on a LibreOffice round trip -- and it is not a near-duplicate of a document already kept: the same
   XML structure and largely the same text.

A kept document is ``<output-root>/<App>/<template id>/<file name>`` with ``source.json`` (the set's provenance
and what normalization did), ``profile.json`` (the library's inspection, an inventory of the objects the
package holds and, for a workbook, its record rows, for rule selection to read) and ``fingerprint.json`` (what the near-duplicate check compares).
Every candidate's outcome and measurements go to ``<output-root>/ledger.jsonl``. A file's own faults settle it for
good; its language, its size and its contact details are judged again by every run from the measurements, under
that run's options, so a rerun with wider caps fetches only the files they now let through. Every run ends with
the pass rates of all the ledger holds. The caps' defaults are set by what a rollout can read: an episode already
runs to ~70k response tokens on the generated files, and every page of a document is one more to inspect.

    python -m taskgen.real_doc.fetch_real_docs --per-app 50     # a pilot: 50 random candidates per app
    python -m taskgen.real_doc.fetch_real_docs --per-app 0      # every candidate

Common Crawl is read with urllib, which honours ``https_proxy``. The crawl's fsspec reader does not (aiohttp
reads proxy variables only when asked to), so it cannot reach data.commoncrawl.org from a host that must use
a proxy.

The helpers the worker processes and the tests need come first; the run itself is the block under
``__main__`` at the end, step by step.
"""

from __future__ import annotations

import argparse
import collections
import hashlib
import io
import json
import multiprocessing
import posixpath
import random
import re
import resource
import shutil
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path, PurePosixPath

from lxml import etree

from taskgen.core.crawl_commoncrawl import (
    DATA_URL,
    INSTRUCTION_TEXT,
    MIME_TYPES,
    OOXML_MAIN_PARTS,
    USER_AGENT,
    contact_details,
    ooxml_opens,
    parse_warc_record,
)
from taskgen.core.office.commoncrawl_data import DEFAULT_CC_DATA_ROOT
from taskgen.core.office.package_scan import (  # noqa: F401
    XML_PARSER,
    jaccard,
    qualified_name,
    rels_part_of,
    resolve_target,
    scan_package,
    text_shingles,
)
from taskgen.core.workflow.plan import FILE_FORMAT_BY_APP

APPS = ("Word", "Excel", "PPT")
DEFAULT_REAL_DOC_ROOT = Path(__file__).resolve().parent / "real_docs"

#: The main part's content type in a plain document; templates, slide shows and macro-enabled packages differ only here.
PLAIN_MAIN_CONTENT_TYPES = {
    "Word": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "Excel": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    "PPT": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}
#: Parts only a macro-enabled package may hold: the VBA project and its signatures, Word's VBA data, and the key
#: bindings and toolbars that call macros.
MACRO_ONLY_CONTENT_TYPES = frozenset(
    {
        "application/vnd.ms-office.vbaProject",
        "application/vnd.ms-office.vbaProjectSignature",
        "application/vnd.ms-office.vbaProjectSignatureAgile",
        "application/vnd.ms-office.vbaProjectSignatureV3",
        "application/vnd.ms-word.vbaData+xml",
        "application/vnd.ms-word.keyMapCustomizations+xml",
        "application/vnd.ms-word.attachedToolbars",
    }
)
#: Excel 4 macro sheets are sheets of the workbook, so removing them would change it; such a workbook is refused.
MACRO_SHEET_CONTENT_TYPES = frozenset(
    {"application/vnd.ms-excel.macrosheet+xml", "application/vnd.ms-excel.intlmacrosheet+xml"}
)
#: docProps fields that name a person or an organisation, cleared in every document.
SCRUBBED_DOCPROPS = {"docProps/core.xml": ("creator", "lastModifiedBy"), "docProps/app.xml": ("Company", "Manager")}

CT_NS, REL_NS = (
    "http://schemas.openxmlformats.org/package/2006/content-types",
    "http://schemas.openxmlformats.org/package/2006/relationships",
)
#: The objects a document holds, counted for rule selection: an element of its content parts, or a part of its package.
OBJECT_INVENTORY = {
    "Word": {
        "paragraphs": ("tag", "w:p"),
        "tables": ("tag", "w:tbl"),
        "inline_images": ("tag", "wp:inline"),
        "floating_objects": ("tag", "wp:anchor"),
        "text_boxes": ("tag", "w:txbxContent"),
        "charts": ("tag", "c:chart"),
        "smartart": ("tag", "dgm:relIds"),
        "list_paragraphs": ("tag", "w:numPr"),
        "fields": ("tag", "w:instrText", "w:fldSimple"),
        "hyperlinks": ("tag", "w:hyperlink"),
        "bookmarks": ("tag", "w:bookmarkStart"),
        "footnotes": ("tag", "w:footnoteReference"),
        "endnotes": ("tag", "w:endnoteReference"),
        "comments": ("tag", "w:commentReference"),
        "tracked_changes": ("tag", "w:ins", "w:del"),
        "content_controls": ("tag", "w:sdt"),
        "sections": ("tag", "w:sectPr"),
        "equations": ("tag", "m:oMath"),
        "headers": ("part", r"^word/header\d+\.xml$"),
        "footers": ("part", r"^word/footer\d+\.xml$"),
    },
    "PPT": {
        "slides": ("part", r"^ppt/slides/slide\d+\.xml$"),
        "pictures": ("tag", "p:pic"),
        "tables": ("tag", "a:tbl"),
        "charts": ("tag", "c:chart"),
        "smartart": ("tag", "dgm:relIds"),
        "groups": ("tag", "p:grpSp"),
        "connectors": ("tag", "p:cxnSp"),
        "placeholders": ("tag", "p:ph"),
        "notes": ("part", r"^ppt/notesSlides/notesSlide\d+\.xml$"),
        "transitions": ("tag", "p:transition"),
        "animations": ("tag", "p:timing"),
        "hyperlinks": ("tag", "a:hlinkClick"),
        "media": ("tag", "a:videoFile", "a:audioFile", "p14:media"),
        "masters": ("part", r"^ppt/slideMasters/slideMaster\d+\.xml$"),
        "layouts": ("part", r"^ppt/slideLayouts/slideLayout\d+\.xml$"),
    },
    "Excel": {
        "sheets": ("part", r"^xl/worksheets/sheet\d+\.xml$"),
        "formulas": ("tag", "x:f"),
        "merged_ranges": ("tag", "x:mergeCell"),
        "conditional_formats": ("tag", "x:conditionalFormatting"),
        "data_validations": ("tag", "x:dataValidation"),
        "charts": ("part", r"^xl/charts/chart\d+\.xml$"),
        "drawings": ("part", r"^xl/drawings/drawing\d+\.xml$"),
        "tables": ("part", r"^xl/tables/table\d+\.xml$"),
        "pivot_tables": ("part", r"^xl/pivotTables/pivotTable\d+\.xml$"),
        "frozen_panes": ("tag", "x:pane"),
        "autofilters": ("tag", "x:autoFilter"),
        "hyperlinks": ("tag", "x:hyperlink"),
        "comments": ("part", r"^xl/comments\d*\.xml$"),
        "defined_names": ("tag", "x:definedName"),
        "sparkline_groups": ("tag", "x14:sparklineGroup"),
    },
}

CJK_IDEOGRAPHS, KANA, HANGUL = (re.compile(r"[㐀-䶿一-鿿豈-﫿]"), re.compile(r"[぀-ヿ]"), re.compile(r"[가-힯]"))
LETTER_RUN = re.compile(r"[^\W\d_]+")
ENGLISH_FUNCTION_WORDS = frozenset(
    "the of and to for on that with by are this from at was will not your you we our can have has "
    "which their they its be it as if all been were would should".split()
)
MIN_LANGUAGE_TOKENS = 20
CHINESE_SHARE, ENGLISH_FUNCTION_WORD_SHARE = 0.3, 0.08

NEAR_DUPLICATE_PATHS, NEAR_DUPLICATE_TEXT = 0.9, 0.5

HTTP_ATTEMPTS, HTTP_TIMEOUT_SECONDS = 6, 120
LIBREOFFICE_TIMEOUT_SECONDS = 180
INSPECTION_MEMORY_BYTES, INSPECTION_TIMEOUT_SECONDS = 8 << 30, 300
UNSETTLED_FAILURES = frozenset({"fetch_failed", "worker_crashed"})


class NotARealDoc(ValueError):
    """A package that cannot be a document at all; ``reason`` is its ledger status."""

    def __init__(self, reason: str, detail: str = ""):
        super().__init__(f"{reason}: {detail}" if detail else reason)
        self.reason = reason


# --------------------------------------------------------------------------------------------
# Helpers


def fetch_record(source: dict) -> bytes:
    """The payload a set's ``source.json`` locates in the crawl, read by byte range and retried with backoff."""
    start, length = source["warc_record_offset"], source["warc_record_length"]
    request = urllib.request.Request(
        DATA_URL + source["warc_filename"],
        headers={"Range": f"bytes={start}-{start + length - 1}", "User-Agent": USER_AGENT},
    )
    for attempt in range(HTTP_ATTEMPTS):
        try:
            with urllib.request.urlopen(request, timeout=HTTP_TIMEOUT_SECONDS) as response:
                return parse_warc_record(response.read())[1]
        except urllib.error.HTTPError as error:
            if error.code not in (429, 500, 502, 503, 504) or attempt == HTTP_ATTEMPTS - 1:
                raise
        except (urllib.error.URLError, TimeoutError, ConnectionError):
            if attempt == HTTP_ATTEMPTS - 1:
                raise
        time.sleep(min(60, 2**attempt) * random.uniform(0.5, 1.5))
    raise AssertionError("unreachable")


def serialize(tree) -> bytes:
    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)


def normalize_package(payload: bytes, app: str) -> tuple[bytes, list[str]]:
    """The plain ``app`` document a package is, and what was changed to make it one; NotARealDoc if it cannot be one."""
    source = zipfile.ZipFile(io.BytesIO(payload))
    names = [info.filename for info in source.infolist()]
    types = etree.fromstring(source.read("[Content_Types].xml"), XML_PARSER)
    overrides = {
        element.get("PartName", "").lstrip("/").casefold(): element
        for element in types
        if element.tag == f"{{{CT_NS}}}Override"
    }
    defaults = {
        element.get("Extension", "").casefold(): element for element in types if element.tag == f"{{{CT_NS}}}Default"
    }

    def content_type(name):
        element = overrides.get(name.casefold())  # an element without children is falsy, so no ``or`` here
        if element is None:
            element = defaults.get(posixpath.splitext(name)[1].lstrip(".").casefold())
        return element.get("ContentType") if element is not None else None

    if macro_sheets := [name for name in names if content_type(name) in MACRO_SHEET_CONTENT_TYPES]:
        raise NotARealDoc("macro_sheets", ", ".join(macro_sheets[:3]))

    changes, rewritten = [], {}
    main = overrides.get(OOXML_MAIN_PARTS[app].casefold())
    if main is None:
        raise NotARealDoc("invalid_package", f"no content type override for {OOXML_MAIN_PARTS[app]}")
    if main.get("ContentType") != PLAIN_MAIN_CONTENT_TYPES[app]:
        changes.append(f"main part content type {main.get('ContentType')} -> {PLAIN_MAIN_CONTENT_TYPES[app]}")
        main.set("ContentType", PLAIN_MAIN_CONTENT_TYPES[app])

    # The macro-only parts, their own relationships, their content types, and every relationship that reaches them.
    removed = {name for name in names if content_type(name) in MACRO_ONLY_CONTENT_TYPES}
    removed |= {rels_part_of(name) for name in removed if rels_part_of(name) in names}
    for name in sorted(removed):
        changes.append(f"removed {name}")
        if (element := overrides.get(name.casefold())) is not None:
            types.remove(element)
    remaining = [name for name in names if name not in removed]
    for extension, element in defaults.items():
        if element.get("ContentType") in MACRO_ONLY_CONTENT_TYPES and not any(
            name.casefold().endswith(f".{extension}") and name.casefold() not in overrides for name in remaining
        ):
            types.remove(element)
    rewritten["[Content_Types].xml"] = serialize(types)

    for rels_name in [name for name in remaining if name.endswith(".rels")]:
        tree = etree.fromstring(source.read(rels_name), XML_PARSER)
        dropped = [
            relationship
            for relationship in tree
            if relationship.get("TargetMode") != "External"
            and resolve_target(rels_name, relationship.get("Target", "")) in removed
        ]
        for relationship in dropped:
            tree.remove(relationship)
            changes.append(f"removed relationship {relationship.get('Id')} in {rels_name}")
        if dropped:
            rewritten[rels_name] = serialize(tree)

    for part, fields in SCRUBBED_DOCPROPS.items():
        if part not in remaining:
            continue
        tree, cleared = etree.fromstring(source.read(part), XML_PARSER), []
        for element in tree:
            if etree.QName(element).localname in fields and (element.text or "").strip():
                element.text = ""
                cleared.append(etree.QName(element).localname)
        if cleared:
            rewritten[part] = serialize(tree)
            changes.append(f"cleared {', '.join(cleared)} in {part}")

    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            if info.filename not in removed:
                target.writestr(info, rewritten.get(info.filename, source.read(info.filename)))
    return output.getvalue(), changes


def object_inventory(app: str, tags: collections.Counter, parts: list[str]) -> dict[str, int]:
    """How many of each object ``OBJECT_INVENTORY`` names the package holds."""
    inventory = {}
    for name, (kind, *specs) in OBJECT_INVENTORY[app].items():
        if kind == "tag":
            inventory[name] = sum(tags[spec] for spec in specs)
        else:
            inventory[name] = sum(bool(re.match(specs[0], part)) for part in parts)
    return inventory


def text_language(text: str) -> str:
    """``zh``, ``en``, ``ja``, ``ko``, ``latin-other``, ``other``, or ``unknown`` when there is too little text to tell."""
    ideographs, kana, hangul = len(CJK_IDEOGRAPHS.findall(text)), len(KANA.findall(text)), len(HANGUL.findall(text))
    words = LETTER_RUN.findall(HANGUL.sub(" ", KANA.sub(" ", CJK_IDEOGRAPHS.sub(" ", text))))
    tokens = ideographs + kana + hangul + len(words)
    if tokens < MIN_LANGUAGE_TOKENS:
        return "unknown"
    if kana >= 0.2 * (ideographs + kana) and ideographs + kana >= CHINESE_SHARE * tokens:
        return "ja"
    if hangul >= CHINESE_SHARE * tokens:
        return "ko"
    if ideographs >= CHINESE_SHARE * tokens:
        return "zh"
    latin = [word for word in words if all(character < "ɐ" for character in word)]
    if len(latin) < 0.5 * tokens:
        return "other"
    english = sum(word.casefold() in ENGLISH_FUNCTION_WORDS for word in latin) / len(latin)
    return "en" if english >= ENGLISH_FUNCTION_WORD_SHARE else "latin-other"


def is_near_duplicate(fingerprint: dict, kept: list[dict]) -> bool:
    paths, shingles = set(fingerprint["paths"]), set(fingerprint["shingles"])
    return any(
        jaccard(paths, set(other["paths"])) >= NEAR_DUPLICATE_PATHS
        and jaccard(shingles, set(other["shingles"])) >= NEAR_DUPLICATE_TEXT
        for other in kept
    )


def pdf_page_count(pdf: bytes) -> int:
    """Pages of a PDF LibreOffice wrote: its page objects, which it writes uncompressed."""
    return len(re.findall(rb"/Type\s*/Page(?![a-zA-Z])", pdf))


def doc_file_name(url: str, app: str, digest: str) -> str:
    """The document's file name: the one its URL gives it when that names an Office file, else ``<app>_<sha1 prefix>``."""
    name = urllib.parse.unquote(PurePosixPath(urllib.parse.urlsplit(url).path).name)
    office_suffixes = {suffix for _, suffix in MIME_TYPES.values()}
    stem, suffix = posixpath.splitext(name)
    stem = re.sub(r"[ _]{2,}", "_", re.sub(r"[^\w\- ]+", "_", stem)).strip(" _-")[:60].strip(" _-")
    if suffix.casefold() not in office_suffixes or not re.search(r"[^\W\d_]", stem):
        stem = f"{app.lower()}_{digest[:8]}"
    return f"{stem}.{FILE_FORMAT_BY_APP[app]}"


def substance_failures(app: str, inspection: dict) -> list[str]:
    """Whether an opened document holds too little to ask edits of."""
    if app == "Word":
        thin = inspection["paragraph_count"] < 3 or inspection["text_character_count"] < 120
    elif app == "PPT":
        thin = inspection["slide_count"] < 2 or inspection["total_text_shapes"] < 2
    else:
        thin = inspection["total_non_empty_cells"] < 8
    return ["too_little_content"] if thin else []


def record_rows(path: Path) -> int:
    """The most rows one sheet of a workbook holds with at least two non-empty values: the records a computed answer
    can be asked over. Read-only, so a sheet merging whole rows costs what its cells cost."""
    from openpyxl import load_workbook

    workbook = load_workbook(path, read_only=True, data_only=False)
    most = 0
    for worksheet in workbook.worksheets:
        rows = sum(
            sum(value is not None and str(value).strip() != "" for value in row) >= 2
            for row in worksheet.iter_rows(values_only=True)
        )
        most = max(most, rows)
    workbook.close()
    return most


class LimitExceeded(RuntimeError):
    """A call run under :func:`run_with_limits` ran out of memory or time, or died."""


def _call_with_memory_cap(sender, memory_bytes: int, function, args: tuple) -> None:
    resource.setrlimit(resource.RLIMIT_AS, (memory_bytes, memory_bytes))
    try:
        sender.send(("ok", function(*args)))
    except BaseException as error:
        sender.send(("error", f"{type(error).__name__}: {error}"[:300]))


def run_with_limits(function, *args, memory_bytes: int, timeout_seconds: float):
    """``function(*args)`` in a child process capped at ``memory_bytes`` of address space and ``timeout_seconds``.

    Its exception is raised here as a LimitExceeded naming it; so is running out of time, or dying without a reply.
    The child comes from a forkserver rather than a fork of the caller, which may hold threads (pyarrow starts some)
    whose locks a fork would copy held; so ``function``, its arguments and its result must pickle.
    """
    context = multiprocessing.get_context("forkserver")
    receiver, sender = context.Pipe(duplex=False)
    process = context.Process(target=_call_with_memory_cap, args=(sender, memory_bytes, function, args), daemon=True)
    process.start()
    sender.close()
    try:
        if not receiver.poll(timeout_seconds):
            raise LimitExceeded(f"no result within {timeout_seconds}s")
        status, value = receiver.recv()
    except EOFError:
        raise LimitExceeded(f"the child died with exit code {process.exitcode}") from None
    finally:
        process.kill()
        process.join()
        receiver.close()
    if status == "error":
        raise LimitExceeded(value)
    return value


def option_failures(app: str, metrics: dict, options: dict) -> list[str]:
    """The failures ``options`` give a file with these measurements: its language, contact details, and size.

    They are judged from the measurements alone, so a rerun under other options judges every file the ledger holds
    again without fetching it; only those that now pass are fetched. A size the file was not measured at -- its
    library did not open it -- is no failure here, since that file has failed already.
    """
    caps, failures = options["caps"], []
    if metrics.get("language") is not None and metrics["language"] not in options["languages"]:
        failures.append(f"language:{metrics['language']}")
    if metrics.get("contact_details") and not options["keep_contact_details"]:
        failures.append("contact_details")
    if metrics.get("file_bytes", 0) > caps["max_file_mb"] * 1024 * 1024:
        failures.append("too_large:file")
    for app_of, metric, cap in (
        ("Word", "pages", "max_word_pages"),
        ("PPT", "slides", "max_slides"),
        ("Excel", "sheets", "max_sheets"),
        ("Excel", "cells", "max_cells"),
    ):
        if app == app_of and (metrics.get(metric) or 0) > caps[cap]:
            failures.append(f"too_large:{metric}")
    return failures


def rejudged_failures(entry: dict, options: dict) -> list[str]:
    """A ledger entry's failures under ``options``: the file's own failures as recorded -- every failure that did not
    follow from a run's languages, caps or contact policy -- and the option failures judged anew under ``options``."""
    own = [
        failure
        for failure in entry["failures"]
        if not failure.startswith(("language:", "too_large:")) and failure != "contact_details"
    ]
    return own + option_failures(entry["app"], entry["metrics"], options)


def scale_metrics(app: str, inspection: dict, pages: int | None) -> dict:
    if app == "Word":
        return {"pages": pages, "paragraphs": inspection["paragraph_count"], "tables": inspection["table_count"]}
    if app == "PPT":
        return {"slides": inspection["slide_count"], "pages": pages}
    return {
        "sheets": inspection["sheet_count"],
        "cells": inspection["total_non_empty_cells"],
        "formula_cells": inspection["total_formula_cells"],
    }


def qualify(candidate: dict, staging_root: Path, options: dict) -> dict:
    """Fetch, normalize, screen and qualify one candidate; stage it under ``staging_root`` if nothing failed.

    Runs in a worker process. Every check whose input is there runs, so the ledger says everything wrong with a
    file rather than its first fault; only a file that cannot be opened stops early.
    """
    from taskgen.core.office.inspector import inspect_office_file
    from taskgen.core.office.renderer import convert_office_file_to_pdf, resave_office_file_in_place

    app, source, template_id = candidate["app"], candidate["source"], candidate["template_id"]
    result = {
        "template_id": template_id,
        "app": app,
        "mime": source.get("mime_detected"),
        "domain": source.get("registered_domain"),
        "failures": [],
        "metrics": {},
        "normalization": [],
    }
    failures, metrics = result["failures"], result["metrics"]

    try:  # the crawl keeps the file it screened beside the set; only its absence asks the crawl for the bytes again
        payload = (
            Path(candidate["local_original"]).read_bytes() if candidate.get("local_original") else fetch_record(source)
        )
    except Exception as error:
        return {**result, "failures": ["fetch_failed"], "error": f"{type(error).__name__}: {error}"[:300]}
    if hashlib.sha1(payload).hexdigest() != source["sha1"]:
        return {**result, "failures": ["sha1_mismatch"]}
    if not ooxml_opens(payload, app):
        return {**result, "failures": ["invalid_package"]}
    try:
        package, result["normalization"] = normalize_package(payload, app)
        scan = scan_package(package, app)
    except NotARealDoc as error:
        return {**result, "failures": [error.reason], "error": str(error)[:300]}
    except (etree.XMLSyntaxError, zipfile.BadZipFile, KeyError, ValueError) as error:
        return {**result, "failures": ["invalid_package"], "error": f"{type(error).__name__}: {error}"[:300]}

    metrics["file_bytes"] = len(package)
    metrics["language"] = text_language(scan["visible_text"])
    metrics["visible_characters"] = len(re.sub(r"\s", "", scan["visible_text"]))
    metrics["contact_details"] = len(contact_details(scan["screen_text"]))
    metrics["contact_details_in_visible_text"] = len(contact_details(scan["visible_text"]))
    if INSTRUCTION_TEXT.search(scan["screen_text"]):
        failures.append("instruction_text")

    workspace = staging_root / template_id
    shutil.rmtree(workspace, ignore_errors=True)
    (workspace / "doc").mkdir(parents=True)
    file_name = doc_file_name(source.get("url", ""), app, source["sha1"])
    doc_path = workspace / "doc" / file_name
    doc_path.write_bytes(package)

    try:
        inspection = run_with_limits(
            inspect_office_file,
            doc_path,
            app,
            memory_bytes=INSPECTION_MEMORY_BYTES,
            timeout_seconds=INSPECTION_TIMEOUT_SECONDS,
        )
    except LimitExceeded as error:
        shutil.rmtree(workspace, ignore_errors=True)
        return {
            **result,
            "failures": [*failures, "library_rejects", *option_failures(app, metrics, options)],
            "error": f"{type(error).__name__}: {error}"[:300],
        }

    pages = None
    try:
        pages = pdf_page_count(
            convert_office_file_to_pdf(
                doc_path, workspace / "render", timeout_seconds=LIBREOFFICE_TIMEOUT_SECONDS
            ).read_bytes()
        )
    except Exception as error:
        failures.append("render_failed")
        result["error"] = f"{type(error).__name__}: {error}"[:300]
    resave_copy = workspace / "resave" / file_name
    resave_copy.parent.mkdir()
    shutil.copy2(doc_path, resave_copy)
    try:
        resave_office_file_in_place(resave_copy, timeout_seconds=LIBREOFFICE_TIMEOUT_SECONDS)
    except Exception as error:
        failures.append("resave_failed")
        result.setdefault("error", f"{type(error).__name__}: {error}"[:300])
    shutil.rmtree(workspace / "render", ignore_errors=True)
    shutil.rmtree(workspace / "resave", ignore_errors=True)

    metrics.update(scale_metrics(app, inspection, pages))
    failures += [*substance_failures(app, inspection), *option_failures(app, metrics, options)]
    objects = object_inventory(app, scan["tags"], scan["parts"])
    result["objects"] = objects
    if failures:
        shutil.rmtree(workspace, ignore_errors=True)
        return result

    records = None
    if app == "Excel":
        try:
            records = run_with_limits(
                record_rows, doc_path, memory_bytes=INSPECTION_MEMORY_BYTES, timeout_seconds=INSPECTION_TIMEOUT_SECONDS
            )
        except LimitExceeded:
            records = 0  # a workbook whose rows cannot be counted is asked no computed answer

    provenance = {key: value for key, value in source.items() if key not in ("pages", "template_id", "added_at")}
    (workspace / "doc" / "source.json").write_text(
        json.dumps(
            {
                "template_id": f"{app}/{template_id}",
                "file_name": file_name,
                "sha1": hashlib.sha1(package).hexdigest(),
                "original": provenance,
                "normalization": result["normalization"],
                "fetched_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            },
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )
    (workspace / "doc" / "profile.json").write_text(
        json.dumps(
            {
                "app": app,
                "file_name": file_name,
                "language": metrics["language"],
                "pages": pages,
                "objects": objects,
                "records": records,
                "inspection": inspection,
            },
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )
    (workspace / "doc" / "fingerprint.json").write_text(
        json.dumps({"paths": sorted(scan["paths"]), "shingles": sorted(text_shingles(scan["visible_text"]))}) + "\n",
        encoding="utf-8",
    )
    result["staged"] = str(workspace / "doc")
    return result


def latest_entries(ledger_path: Path) -> dict[tuple[str, str], dict]:
    """Each candidate's latest ledger entry, by (app, template id)."""
    latest = {}
    if ledger_path.is_file():
        for line in ledger_path.read_text(encoding="utf-8").splitlines():
            entry = json.loads(line)
            latest[(entry["app"], entry["template_id"])] = entry
    return latest


def quantiles(values: list[float]) -> str:
    if not values:
        return "-"
    values = sorted(values)
    pick = lambda q: values[min(len(values) - 1, int(q * len(values)))]
    return f"p50 {pick(0.5):g} | p90 {pick(0.9):g} | max {values[-1]:g}"


def report(entries: list[dict], options: dict) -> str:
    """The pass rates of every candidate the ledger holds, by app, under ``options``: outcome, each check's failures,
    languages and sizes. A rejected file is judged again under ``options``; one that would now pass but has not been
    tried again is ``pending``."""
    entries = [
        entry
        if entry["status"] == "accepted"
        else {
            **entry,
            "failures": (failures := rejudged_failures(entry, options)),
            "status": failures[0] if failures else "pending",
        }
        for entry in entries
    ]
    lines = []
    for app in APPS:
        rows = [entry for entry in entries if entry["app"] == app]
        if not rows:
            continue
        accepted = [entry for entry in rows if entry["status"] == "accepted"]
        opened = [entry for entry in rows if "language" in entry["metrics"]]
        lines.append(f"\n## {app}: {len(accepted)}/{len(rows)} accepted ({len(accepted) / len(rows):.0%})")
        lines.append(
            "   status:   "
            + ", ".join(f"{k} {v}" for k, v in collections.Counter(e["status"] for e in rows).most_common())
        )
        lines.append(
            "   failures: "
            + ", ".join(
                f"{k} {v} ({v / len(rows):.0%})"
                for k, v in collections.Counter(f for e in rows for f in e["failures"]).most_common()
            )
        )
        lines.append(
            "   language: "
            + ", ".join(
                f"{k} {v}" for k, v in collections.Counter(e["metrics"]["language"] for e in opened).most_common()
            )
        )
        normalized = collections.Counter(
            (
                "macros removed"
                if any(change.startswith("removed") for change in e["normalization"])
                else "content type changed"
                if any("content type" in change for change in e["normalization"])
                else "docProps cleared only"
            )
            for e in rows
            if e["normalization"]
        )
        lines.append(
            f"   mime: {dict(collections.Counter(e['mime'].rsplit('.', 1)[-1] for e in rows))} | normalized: {dict(normalized)}"
        )
        for metric in ("pages", "slides", "paragraphs", "sheets", "cells", "file_bytes"):
            values = [e["metrics"][metric] for e in opened if e["metrics"].get(metric) is not None]
            if values:
                lines.append(f"   {metric:<11} {quantiles(values)}")
        if accepted:
            objects = collections.Counter()
            for entry in accepted:
                objects.update({name: bool(count) for name, count in entry.get("objects", {}).items()})
            lines.append(
                "   accepted documents holding: "
                + ", ".join(f"{name} {count / len(accepted):.0%}" for name, count in objects.most_common())
            )
    lines.append(f"\nlanguages: {sorted(options['languages'])} | caps: {options['caps']}")
    return "\n".join(lines)


# --------------------------------------------------------------------------------------------
# The run


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument(
        "--per-app", type=int, default=50, help="candidates to try per app this run, drawn at random; 0 tries all"
    )
    parser.add_argument("--apps", nargs="+", choices=APPS, default=list(APPS))
    parser.add_argument(
        "--languages", nargs="+", default=["en"], help="languages a document's own text may be in, e.g. en zh"
    )
    parser.add_argument(
        "--keep-contact-details", action="store_true", help="keep files whose text carries emails, phone or ID numbers"
    )
    parser.add_argument("--max-file-mb", type=float, default=10.0)
    parser.add_argument("--max-word-pages", type=int, default=25)
    parser.add_argument("--max-slides", type=int, default=40)
    parser.add_argument("--max-sheets", type=int, default=12)
    parser.add_argument("--max-cells", type=int, default=50000)
    parser.add_argument("--workers", type=int, default=16)
    parser.add_argument("--seed", type=int, default=0)
    parser.add_argument("--cc-data-root", type=Path, default=DEFAULT_CC_DATA_ROOT)
    parser.add_argument("--output-root", type=Path, default=DEFAULT_REAL_DOC_ROOT)
    args = parser.parse_args()
    caps = {
        "max_file_mb": args.max_file_mb,
        "max_word_pages": args.max_word_pages,
        "max_slides": args.max_slides,
        "max_sheets": args.max_sheets,
        "max_cells": args.max_cells,
    }
    options = {"languages": set(args.languages), "keep_contact_details": args.keep_contact_details, "caps": caps}
    output_root = args.output_root.resolve()
    ledger_path, staging_root = output_root / "ledger.jsonl", output_root / ".staging"
    output_root.mkdir(parents=True, exist_ok=True)

    # 1. The candidates: every Common Crawl set, less those a past run settled for good
    #    under these options. A kept document stays kept, whatever the options; a rejected file stays rejected while it
    #    fails under them -- so a rerun with wider caps or more languages fetches only the files those let through --
    #    and a download that kept failing is tried again.
    settled = {
        key
        for key, entry in latest_entries(ledger_path).items()
        if entry["status"] == "accepted"
        or (entry["status"] not in UNSETTLED_FAILURES and rejudged_failures(entry, options))
    }
    candidates = collections.defaultdict(list)
    for source_file in sorted(args.cc_data_root.glob("*/*/source.json")):
        app, template_id = source_file.parent.parent.name, source_file.parent.name
        source = json.loads(source_file.read_text(encoding="utf-8"))
        if app in args.apps and source.get("source") == "commoncrawl" and (app, template_id) not in settled:
            original = next(source_file.parent.glob("original.*"), None)
            candidates[app].append(
                {
                    "app": app,
                    "template_id": template_id,
                    "source": source,
                    "local_original": str(original) if original else None,
                }
            )
    rng = random.Random(args.seed)
    chosen = [
        candidate
        for app in args.apps
        for candidate in (
            rng.sample(candidates[app], min(args.per_app, len(candidates[app]))) if args.per_app else candidates[app]
        )
    ]
    print(
        "unsettled candidates:", {app: len(candidates[app]) for app in args.apps}, "| trying", len(chosen), flush=True
    )

    # 2. The documents already kept, which a new one must not near-duplicate.
    kept = collections.defaultdict(list)
    for app in APPS:
        for fingerprint_file in sorted((output_root / app).glob("*/fingerprint.json")):
            kept[app].append(json.loads(fingerprint_file.read_text(encoding="utf-8")))

    # 3. Qualify the candidates side by side; keep each that passes and is no near-duplicate, and settle every one.
    shutil.rmtree(staging_root, ignore_errors=True)
    staging_root.mkdir(parents=True)
    tally = collections.Counter()
    with ProcessPoolExecutor(args.workers, mp_context=multiprocessing.get_context("spawn")) as pool:
        futures = {pool.submit(qualify, candidate, staging_root, options): candidate for candidate in chosen}
        for done, future in enumerate(as_completed(futures), start=1):
            candidate = futures[future]
            try:
                result = future.result()
            except Exception as error:  # a worker that died, or a check that raised where none should
                result = {
                    "template_id": candidate["template_id"],
                    "app": candidate["app"],
                    "mime": candidate["source"].get("mime_detected"),
                    "failures": ["worker_crashed"],
                    "metrics": {},
                    "normalization": [],
                    "error": f"{type(error).__name__}: {error}"[:300],
                }

            if not result["failures"]:
                staged = Path(result.pop("staged"))
                fingerprint = json.loads((staged / "fingerprint.json").read_text(encoding="utf-8"))
                if is_near_duplicate(fingerprint, kept[result["app"]]):
                    result["failures"].append("near_duplicate")
                else:
                    target = output_root / result["app"] / result["template_id"]
                    shutil.rmtree(target, ignore_errors=True)
                    target.parent.mkdir(parents=True, exist_ok=True)
                    shutil.move(staged, target)
                    kept[result["app"]].append(fingerprint)
                shutil.rmtree(staged.parent, ignore_errors=True)

            result["status"] = result["failures"][0] if result["failures"] else "accepted"
            result["settled_at"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
            with ledger_path.open("a", encoding="utf-8") as ledger_file:
                ledger_file.write(json.dumps(result, ensure_ascii=False) + "\n")
            tally[result["status"]] += 1
            if done % 10 == 0 or done == len(chosen):
                print(f"settled {done}/{len(chosen)} |", dict(tally.most_common()), flush=True)

    shutil.rmtree(staging_root, ignore_errors=True)

    # 4. The pass rates of everything the ledger now holds, latest outcome per candidate, under these options.
    print(report(list(latest_entries(ledger_path).values()), options), flush=True)
