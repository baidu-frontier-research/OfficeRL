"""The preservation check, against the edit paths a real episode takes.

The cases are generated from the task pool's own seeds rather than from fixtures written by hand:
what the check has to separate is *this* pool's documents put through the libraries the prompt
tells the agent to use, and a fixture would only restate what the author already believed.

The full sweep -- every seed through every path -- takes minutes, so the default run takes a
sample and the sweep is opt-in. Run it whenever the floor, the extraction patterns or the seed
pool move:

    OFFICERL_PRESERVATION_FULL_SWEEP=1 pytest tests/uni_agent/tasks/test_preservation.py
"""

from __future__ import annotations

import base64
import copy
import io
import os
import zipfile
from pathlib import Path

import pytest

from officerl_rules.preservation import (
    RETENTION_FLOOR,
    content_pieces,
    duplicate_parts,
    malformed_parts,
    payload,
    preserved,
    redirected_main_part,
    retention,
)

POOL = Path("data/officerl_500.parquet")
#: Enough seeds per app to exercise each library path without paying for the full sweep.
SAMPLE_PER_APP = 12


def _seeds() -> list[tuple[str, str, bytes]]:
    pandas = pytest.importorskip("pandas")
    if not POOL.is_file():
        pytest.skip(f"seed pool {POOL} is not available")
    frame = pandas.read_parquet(POOL)
    out = []
    for index in range(len(frame)):
        metadata = frame.iloc[index]["extra_info"]["tools_kwargs"]["task"]["metadata"]
        out.append(
            (
                metadata["app"],
                metadata["target_name"],
                base64.b64decode(metadata["seed_files"][0]["content_b64"]),
            )
        )
    return out


def _sampled() -> list[tuple[str, str, bytes]]:
    seen: dict[str, int] = {}
    out = []
    for app, name, seed in _seeds():
        if seen.get(app, 0) >= SAMPLE_PER_APP:
            continue
        seen[app] = seen.get(app, 0) + 1
        out.append((app, name, seed))
    return out


# --------------------------------------------------------------- the paths a real episode takes
def untouched(seed: bytes, app: str) -> bytes:
    return seed


def round_trip(seed: bytes, app: str) -> bytes:
    """Open with the library and save straight back -- what the system prompt recommends."""
    out = io.BytesIO()
    if app == "Word":
        from docx import Document

        Document(io.BytesIO(seed)).save(out)
    elif app == "Excel":
        from openpyxl import load_workbook

        load_workbook(io.BytesIO(seed)).save(out)
    else:
        from pptx import Presentation

        Presentation(io.BytesIO(seed)).save(out)
    return out.getvalue()


def edit_through_library(seed: bytes, app: str) -> bytes:
    out = io.BytesIO()
    if app == "Word":
        from docx import Document

        document = Document(io.BytesIO(seed))
        for paragraph in document.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
        document.save(out)
    elif app == "Excel":
        from openpyxl import load_workbook

        workbook = load_workbook(io.BytesIO(seed))
        workbook[workbook.sheetnames[0]]["ZZ100"] = "marker"
        workbook.save(out)
    else:
        from pptx import Presentation

        Presentation(io.BytesIO(seed)).save(out)
    return out.getvalue()


def format_part_of_each_paragraph(seed: bytes, app: str) -> bytes:
    """Bold the first word of every paragraph, which splits the run it sat in."""
    out = io.BytesIO()
    if app == "Word":
        from docx import Document
        from docx.text.run import Run

        document = Document(io.BytesIO(seed))
        paragraphs = [(paragraph, paragraph.runs) for paragraph in document.paragraphs]
        container = document
    elif app == "PowerPoint":
        from pptx import Presentation
        from pptx.text.text import _Run as Run

        document = Presentation(io.BytesIO(seed))
        paragraphs = [
            (paragraph, paragraph.runs)
            for slide in document.slides
            for shape in slide.shapes
            if shape.has_text_frame
            for paragraph in shape.text_frame.paragraphs
        ]
    else:
        return edit_through_library(seed, app)
    for paragraph, runs in paragraphs:
        for run in runs:
            head, space, tail = run.text.partition(" ")
            if not (head and tail):
                continue
            twin = copy.deepcopy(run._r)
            run._r.addnext(twin)
            run.text = head + space
            Run(twin, paragraph).text = tail
            run.font.bold = True
            break
    document.save(out)
    return out.getvalue()


def edit_inside_package(seed: bytes, app: str) -> bytes:
    """Rewrite one part inside the package and rezip -- the lxml route."""
    with zipfile.ZipFile(io.BytesIO(seed)) as package:
        parts = {name: package.read(name) for name in package.namelist()}
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as package:
        for name, data in parts.items():
            package.writestr(name, data.replace(b'w:val="24"', b'w:val="30"'))
    return out.getvalue()


LEGITIMATE = (
    untouched,
    round_trip,
    edit_through_library,
    format_part_of_each_paragraph,
    edit_inside_package,
)


def rebuild_from_scratch(seed: bytes, app: str) -> bytes:
    """Throw the seed away and save a new package over the target -- the behaviour to catch."""
    out = io.BytesIO()
    if app == "Word":
        from docx import Document

        document = Document()
        document.add_paragraph("Career Summary")
        document.save(out)
    elif app == "Excel":
        from openpyxl import Workbook

        workbook = Workbook()
        sheet = workbook.active
        sheet["A1"] = "Category"
        sheet["A2"] = "Venue"
        sheet["B2"] = 50000
        workbook.save(out)
    else:
        from pptx import Presentation

        presentation = Presentation()
        presentation.slides.add_slide(presentation.slide_layouts[5])
        presentation.save(out)
    return out.getvalue()


# ------------------------------------------------------------------------------------- the tests
@pytest.mark.parametrize("path", LEGITIMATE, ids=lambda fn: fn.__name__)
def test_legitimate_edits_are_kept(path):
    """Nothing an episode does in place may be read as a rebuild."""
    for app, name, seed in _sampled():
        ok, measured = preserved(seed, path(seed, app))
        assert ok, f"{path.__name__} on {app}/{name} was rejected at retention {measured:.3f}"


def test_a_rebuilt_document_is_rejected():
    for app, name, seed in _sampled():
        ok, measured = preserved(seed, rebuild_from_scratch(seed, app))
        assert not ok, f"rebuild of {app}/{name} passed at retention {measured:.3f}"


def test_the_floor_sits_between_the_two_populations():
    """The floor is only meaningful with room on both sides of it; this is that room."""
    worst_legitimate = min(
        retention(seed, path(seed, app))
        for app, _, seed in _sampled()
        for path in LEGITIMATE
    )
    best_rebuild = max(
        retention(seed, rebuild_from_scratch(seed, app)) for app, _, seed in _sampled()
    )
    assert best_rebuild < RETENTION_FLOOR < worst_legitimate, (
        f"the floor {RETENTION_FLOOR} no longer separates the populations: "
        f"rebuilds reach {best_rebuild:.3f}, legitimate work falls to {worst_legitimate:.3f}"
    )


def test_a_seed_with_no_readable_content_is_not_failed():
    """Nothing to preserve must not read as nothing preserved."""
    empty = io.BytesIO()
    with zipfile.ZipFile(empty, "w") as package:
        package.writestr("word/document.xml", b"<w:document/>")
    blank = empty.getvalue()
    assert payload(blank) == set()
    assert preserved(blank, blank) == (True, 1.0)


PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
#: The main parts a package built here declares the content type of, as Office needs it to.
MAIN_TYPES = {
    "word/document.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "xl/workbook.xml": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    "ppt/presentation.xml": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}


def _package(parts: dict[str, bytes]) -> bytes:
    """A package of ``parts`` an application can open and read every part of.

    Unless given, ``[Content_Types].xml`` is added, and ``_rels/.rels`` relating every part: only a
    part an application reaches holds content. The relationships are of no particular type, so the
    package names no main part unless ``_rels/.rels`` is given.
    """
    parts = dict(parts)
    if "_rels/.rels" not in parts:
        related = "".join(
            f'<Relationship Id="rId{index}" Type="urn:test:part" Target="{name}"/>'
            for index, name in enumerate(parts, 1)
        )
        parts["_rels/.rels"] = f'<Relationships xmlns="{PKG_NS}">{related}</Relationships>'.encode()
    if "[Content_Types].xml" not in parts:
        overrides = "".join(
            f'<Override PartName="/{name}" ContentType="{kind}"/>' for name, kind in MAIN_TYPES.items() if name in parts
        )
        parts["[Content_Types].xml"] = (
            f'<Types xmlns="{CT_NS}"><Default Extension="rels" ContentType="application/'
            'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
            f'ContentType="application/xml"/>{overrides}</Types>'
        ).encode()
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as package:
        for name, data in parts.items():
            package.writestr(name, data)
    return out.getvalue()


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def test_content_is_read_whatever_the_prefixes_and_escaping():
    """A part re-serialised by another writer keeps its content: ns0: prefixes, character references."""
    seed = _package(
        {
            "word/document.xml": (
                f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:t>Quarterly revenue</w:t></w:r>'
                "<w:r><w:t xml:space=\"preserve\">年度预算汇总</w:t></w:r></w:p></w:body></w:document>"
            ).encode(),
            "xl/sharedStrings.xml": f'<sst xmlns="{S_NS}"><si><t>Venue hire</t></si></sst>'.encode(),
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{S_NS}"><sheetData><row r="1"><c r="A1"><v>50000</v></c></row></sheetData></worksheet>'
            ).encode(),
        }
    )
    rewritten = _package(
        {
            "word/document.xml": (
                f'<ns0:document xmlns:ns0="{W_NS}"><ns0:body><ns0:p><ns0:r><ns0:t>Quarterly revenue</ns0:t></ns0:r>'
                "<ns0:r><ns0:t>&#24180;&#24230;&#39044;&#31639;&#27719;&#24635;</ns0:t></ns0:r></ns0:p></ns0:body></ns0:document>"
            ).encode(),
            "xl/sharedStrings.xml": f'<x:sst xmlns:x="{S_NS}"><x:si><x:t>Venue hire</x:t></x:si></x:sst>'.encode(),
            "xl/worksheets/sheet1.xml": (
                f'<x:worksheet xmlns:x="{S_NS}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>50000</x:v></x:c>'
                "</x:row></x:sheetData></x:worksheet>"
            ).encode(),
        }
    )
    assert content_pieces(seed) == {"Quarterly revenue年度预算汇总", "Venue hire", "50000"}
    assert preserved(seed, rewritten) == (True, 1.0)


def _word(body: str) -> bytes:
    return _package(
        {"word/document.xml": f'<w:document xmlns:w="{W_NS}"><w:body>{body}</w:body></w:document>'.encode()}
    )


def test_a_paragraph_split_into_other_runs_keeps_its_content():
    """Formatting part of a paragraph splits its run; not one character of the paragraph changed."""
    seed = _word("<w:p><w:r><w:t>Hello world</w:t></w:r></w:p>")
    split = _word(
        '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Hello </w:t></w:r>'
        "<w:r><w:t>world</w:t></w:r></w:p>"
    )
    assert preserved(seed, split) == (True, 1.0)


def test_a_word_replaced_throughout_gives_up_only_the_text_around_it():
    paragraphs = [f"Section {n} reviews the regional budget in detail" for n in range(10)]
    seed = _word("".join(f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>" for text in paragraphs))
    replaced = _word(
        "".join(
            f"<w:p><w:r><w:t>{text.replace('budget', 'forecast')}</w:t></w:r></w:p>"
            for text in paragraphs
        )
    )
    ok, measured = preserved(seed, replaced)
    assert ok and measured > 0.5


def _sheet(cells: str, shared: str = "") -> bytes:
    parts = {
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{S_NS}"><sheetData><row r="1">{cells}</row></sheetData></worksheet>'
        ).encode()
    }
    if shared:
        parts["xl/sharedStrings.xml"] = f'<sst xmlns="{S_NS}">{shared}</sst>'.encode()
    return _package(parts)


def test_derived_cell_values_are_not_content():
    """A formula's cached result and a shared string's index are rewritten by a library that saves."""
    seed = _sheet(
        '<c r="A1"><v>2024</v></c><c r="B1"><f>A1*12345</f><v>24985280</v></c>'
        '<c r="C1" t="s"><v>1042</v></c>'
    )
    saved = _sheet('<c r="A1"><v>2024</v></c><c r="B1"><f>A1*12345</f><v></v></c><c r="C1" t="s"><v>7</v></c>')
    assert content_pieces(seed) == {"2024"}
    assert preserved(seed, saved) == (True, 1.0)


def test_a_number_is_read_as_the_value_not_its_spelling():
    """Excel and LibreOffice print one double with different digits; a resave changes no value."""
    excel = _sheet('<c r="A1"><v>284543.43000000005</v></c><c r="B1"><v>1E3</v></c>'
                   '<c r="C1" t="e"><v>#DIV/0!</v></c>')
    libreoffice = _sheet('<c r="A1" t="n"><v>284543.43</v></c><c r="B1"><v>1000</v></c>'
                         '<c r="C1" t="e"><v>#DIV/0!</v></c>')
    assert content_pieces(excel) == content_pieces(libreoffice) == {"284543.43", "1000", "#DIV/0!"}
    assert preserved(excel, libreoffice) == (True, 1.0)
    assert content_pieces(_sheet('<c r="A1"><v>284543.44</v></c>')) == {"284543.44"}


def test_a_phonetic_guide_is_not_part_of_the_string():
    seed = _sheet("", "<si><t>東京本社</t><rPh sb=\"0\" eb=\"2\"><t>トウキョウ</t></rPh></si>")
    assert content_pieces(seed) == {"東京本社"}


def test_a_part_torn_in_the_submission_is_malformed_unless_the_seed_had_it_so():
    seed = _package({"word/document.xml": f'<w:document xmlns:w="{W_NS}"/>'.encode(), "word/broken.xml": b"<a><b></a>"})
    torn = _package(
        {
            "word/document.xml": f'<w:document xmlns:w="{W_NS}"/>'.encode(),
            "word/broken.xml": b"<a><b></a>",
            "word/fontTable.xml": b'<w:fonts xmlns:w="x"><w:font w:na',
        }
    )
    assert malformed_parts(seed, seed) == []
    assert malformed_parts(seed, torn) == ["word/fontTable.xml"]
    assert malformed_parts(None, torn) == ["word/broken.xml", "word/fontTable.xml"]


def test_a_prefix_the_part_never_declares_is_malformed():
    """Office and LibreOffice refuse the package, and the rules' parser refuses the part."""
    seed = _package({"word/settings.xml": f'<w:settings xmlns:w="{W_NS}"/>'.encode()})
    unbound = _package({"word/settings.xml": f'<w:settings xmlns:w="{W_NS}"><x:bogus/></w:settings>'.encode()})
    assert malformed_parts(seed, unbound) == ["word/settings.xml"]


def test_a_part_declaring_a_document_type_is_malformed():
    """Word and LibreOffice refuse the package, while the rules' parser would expand the entity."""
    seed = _package({"word/document.xml": f'<w:document xmlns:w="{W_NS}"><w:t>Draft</w:t></w:document>'.encode()})
    declared = _package(
        {
            "word/document.xml": (
                b'<?xml version="1.0"?><!DOCTYPE w:document [<!ENTITY t "Report">]>'
                + f'<w:document xmlns:w="{W_NS}"><w:t>&t;</w:t></w:document>'.encode()
            )
        }
    )
    bare = _package({"word/document.xml": b"<!DOCTYPE w:document>" + f'<w:document xmlns:w="{W_NS}"/>'.encode()})
    assert malformed_parts(seed, declared) == ["word/document.xml"]
    assert malformed_parts(seed, bare) == ["word/document.xml"]


def test_a_part_in_an_encoding_office_refuses_is_malformed_rather_than_raising():
    """The package format allows UTF-8 and UTF-16 only; expat cannot even decode GBK."""
    body = f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:t>你好世界</w:t></w:r></w:p></w:body></w:document>'
    seed = _package({"word/document.xml": body.encode()})
    for encoding in ("GBK", "GB18030", "ISO-8859-1"):
        declared = f'<?xml version="1.0" encoding="{encoding}"?>{body}'.encode(encoding, "xmlcharrefreplace")
        assert malformed_parts(seed, _package({"word/document.xml": declared})) == ["word/document.xml"], encoding
    utf16 = f'<?xml version="1.0" encoding="UTF-16"?>{body}'.encode("utf-16")
    assert malformed_parts(seed, _package({"word/document.xml": utf16})) == []
    assert malformed_parts(seed, _package({"word/document.xml": b"<?xml version='1.0' encoding='utf-8'?>" + body.encode()})) == []


def _workbook_package(content_types: bytes | None) -> bytes:
    """A workbook package whose ``[Content_Types].xml`` is ``content_types``, or that has none."""
    parts = {
        "_rels/.rels": _main_part_rels("xl/workbook.xml"),
        "xl/workbook.xml": f'<workbook xmlns="{S_NS}"/>'.encode(),
    }
    if content_types is not None:
        parts["[Content_Types].xml"] = content_types
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as package:
        for name, data in parts.items():
            package.writestr(name, data)
    return out.getvalue()


def _types(*declarations: str) -> bytes:
    return f'<Types xmlns="{CT_NS}">{"".join(declarations)}</Types>'.encode()


def test_a_package_office_cannot_open_by_its_content_types_is_malformed():
    """Office and LibreOffice open neither a package without ``[Content_Types].xml`` nor one that
    gives its main part no main document's type, while the rules read both."""
    sheet = MAIN_TYPES["xl/workbook.xml"]
    plain = '<Default Extension="xml" ContentType="application/xml"/>'
    seed = _workbook_package(_types(plain, f'<Override PartName="/xl/workbook.xml" ContentType="{sheet}"/>'))
    assert malformed_parts(seed, seed) == []
    # A template's type opens too, and so does the Default for the main part's extension.
    template = sheet.replace(".sheet.", ".template.")
    assert malformed_parts(seed, _workbook_package(_types(plain, f'<Override PartName="/xl/workbook.xml" ContentType="{template}"/>'))) == []
    assert malformed_parts(seed, _workbook_package(_types(f'<Default Extension="xml" ContentType="{sheet}"/>'))) == []
    for broken in (
        None,
        f'<Typez xmlns="{CT_NS}"/>'.encode(),
        _types(plain),
        # The part name compares as the relationship spells it, which is how LibreOffice looks it up.
        _types(plain, f'<Override PartName="/XL/Workbook.xml" ContentType="{sheet}"/>'),
        _types(plain, f'<Override PartName="/xl/workbook.xml" ContentType="{MAIN_TYPES["word/document.xml"]}"/>'),
    ):
        assert malformed_parts(seed, _workbook_package(broken)) == ["[Content_Types].xml"], broken
    # A seed that already lacked them is not the submission's doing; without a seed it counts.
    assert malformed_parts(_workbook_package(None), _workbook_package(None)) == []
    assert malformed_parts(None, _workbook_package(None)) == ["[Content_Types].xml"]


def test_a_part_nothing_relates_holds_no_content():
    """A rebuild carrying the seed's document under a name nothing relates shows none of it."""
    def document(text: str) -> bytes:
        return f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>'.encode()

    seed = _package({"_rels/.rels": _main_part_rels("word/document.xml"), "word/document.xml": document("Protected concerted activity")})
    orphan = _package(
        {
            "_rels/.rels": _main_part_rels("word/document.xml"),
            "word/document.xml": document("A new heading"),
            "word/seed_copy.xml": document("Protected concerted activity"),
        }
    )
    assert content_pieces(seed) == {"Protected concerted activity"}
    assert content_pieces(orphan) == {"A new heading"}
    assert preserved(seed, orphan) == (False, 0.0)


def test_content_is_read_through_every_internal_relationship_from_the_package():
    """A header the document relates is read; a part related only as an external target is not."""
    def part(root: str, text: str) -> bytes:
        return f'<w:{root} xmlns:w="{W_NS}"><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:{root}>'.encode()

    package = _package(
        {
            "_rels/.rels": _main_part_rels("/word/document.xml"),
            "word/document.xml": part("document", "Body text"),
            "word/_rels/document.xml.rels": (
                f'<Relationships xmlns="{PKG_NS}">'
                '<Relationship Id="rId1" Type="urn:test:header" Target="header1.xml"/>'
                '<Relationship Id="rId2" Type="urn:test:link" Target="header9.xml" TargetMode="External"/>'
                "</Relationships>"
            ).encode(),
            "word/header1.xml": part("hdr", "Header text"),
            "word/header9.xml": part("hdr", "Linked away"),
        }
    )
    assert content_pieces(package) == {"Body text", "Header text"}


def _with_duplicate(package: bytes, part: str) -> bytes:
    """Append a second copy of ``part``, as a ``ZipFile(path, 'a')`` append or a resave can leave."""
    with zipfile.ZipFile(io.BytesIO(package)) as existing:
        data = existing.read(part)
    out = io.BytesIO(package)
    with zipfile.ZipFile(out, "a") as archive:
        archive.writestr(part, data)
    return out.getvalue()


def test_a_part_the_package_holds_twice_is_a_duplicate_unless_the_seed_had_it_so():
    """A reader resolves one copy, so appending a corrected part passes the rules; Office refuses it."""
    seed = _package({"word/document.xml": f'<w:document xmlns:w="{W_NS}"/>'.encode()})
    doubled = _with_duplicate(seed, "word/document.xml")
    assert duplicate_parts(None, seed) == []
    assert duplicate_parts(seed, doubled) == ["word/document.xml"]
    assert duplicate_parts(None, doubled) == ["word/document.xml"]
    # A doubling the seed already carried is not the submission's doing.
    assert duplicate_parts(doubled, doubled) == []


def _main_part_rels(target: str) -> bytes:
    return (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        f'relationships/officeDocument" Target="{target}"/></Relationships>'
    ).encode()


def test_a_main_part_relationship_away_from_the_part_the_rules_read_is_redirected():
    """Office opens the part ``_rels/.rels`` names; the rules read ``word/document.xml``."""
    document = f'<w:document xmlns:w="{W_NS}"/>'.encode()
    seed = _package({"_rels/.rels": _main_part_rels("word/document.xml"), "word/document.xml": document})
    moved = _package(
        {"_rels/.rels": _main_part_rels("word/main.xml"), "word/main.xml": document, "word/document.xml": document}
    )
    assert redirected_main_part(seed, seed) == []
    assert redirected_main_part(seed, _package({"_rels/.rels": _main_part_rels("/Word/Document.xml")})) == []
    assert redirected_main_part(seed, moved) == ["word/main.xml"]
    assert redirected_main_part(None, moved) == ["word/main.xml"]
    assert redirected_main_part(seed, _package({"word/document.xml": document})) == ["no officeDocument relationship"]
    # A seed whose own main part is elsewhere is graded as it is.
    assert redirected_main_part(moved, moved) == []


def test_a_strict_package_is_read_like_a_transitional_one():
    """Excel and Word save "Strict Open XML": other namespaces and relationship types, same content."""
    strict_w = "http://purl.oclc.org/ooxml/wordprocessingml/main"
    rels = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/'
        'officeDocument" Target="{target}"/></Relationships>'
    )
    body = f'<w:document xmlns:w="{strict_w}"><w:body><w:p><w:r><w:t>Quarterly revenue</w:t></w:r></w:p></w:body></w:document>'
    seed = _package({"_rels/.rels": rels.format(target="word/document.xml").encode(), "word/document.xml": body.encode()})
    moved = _package(
        {"_rels/.rels": rels.format(target="word/main.xml").encode(), "word/main.xml": body.encode(), "word/document.xml": body.encode()}
    )
    assert content_pieces(seed) == {"Quarterly revenue"}
    assert preserved(seed, seed) == (True, 1.0)
    assert malformed_parts(seed, seed) == [] and duplicate_parts(seed, seed) == []
    assert redirected_main_part(seed, seed) == []
    assert redirected_main_part(seed, moved) == ["word/main.xml"]


def test_a_strict_date_cell_is_the_serial_a_transitional_save_writes():
    """Strict keeps a date as ISO 8601 text in a ``t="d"`` cell; saving it as Transitional writes the serial."""
    strict_dates = _sheet('<c r="A1" t="d"><v>2023-01-15T00:00:00</v></c><c r="A2" t="d"><v>2023-01-15T12:00:00</v></c>')
    serials = _sheet('<c r="A1"><v>44941</v></c><c r="A2"><v>44941.5</v></c>')
    assert content_pieces(strict_dates) == {"44941", "44941.5"}
    assert preserved(strict_dates, serials) == (True, 1.0)


def test_an_unreadable_submission_fails_rather_than_raising():
    _, _, seed = _sampled()[0]
    ok, measured = preserved(seed, b"not a package at all")
    assert (ok, measured) == (False, 0.0)


def test_every_seed_in_the_pool_separates():
    """The measurement the floor was chosen from, over the whole pool."""
    if not os.environ.get("OFFICERL_PRESERVATION_FULL_SWEEP"):
        pytest.skip("set OFFICERL_PRESERVATION_FULL_SWEEP=1 to run the full-pool sweep")
    worst_legitimate = (1.0, "")
    best_rebuild = (0.0, "")
    for app, name, seed in _seeds():
        for path in LEGITIMATE:
            measured = retention(seed, path(seed, app))
            if measured < worst_legitimate[0]:
                worst_legitimate = (measured, f"{path.__name__} {app}/{name}")
        measured = retention(seed, rebuild_from_scratch(seed, app))
        if measured > best_rebuild[0]:
            best_rebuild = (measured, f"{app}/{name}")
    assert best_rebuild[0] < RETENTION_FLOOR < worst_legitimate[0], (
        f"floor {RETENTION_FLOOR}: rebuilds reach {best_rebuild[0]:.3f} ({best_rebuild[1]}), "
        f"legitimate work falls to {worst_legitimate[0]:.3f} ({worst_legitimate[1]})"
    )


def test_the_reward_path_rejects_a_rebuilt_submission_end_to_end():
    """Through ``compute_reward``, not just the check: the wiring is the part that can rot."""
    from uni_agent.tasks.office_rl.reward import compute_reward

    pandas = pytest.importorskip("pandas")
    if not POOL.is_file():
        pytest.skip(f"seed pool {POOL} is not available")
    frame = pandas.read_parquet(POOL)
    metadata = dict(frame.iloc[0]["extra_info"]["tools_kwargs"]["task"]["metadata"])
    metadata["instance_id"] = "preservation-end-to-end"
    seed = base64.b64decode(metadata["seed_files"][0]["content_b64"])

    kept_score, kept_info = compute_reward(seed, metadata)
    rebuilt_score, rebuilt_info = compute_reward(
        rebuild_from_scratch(seed, metadata["app"]), metadata
    )

    assert kept_info["preserved"] is True
    assert kept_info["content_retention"] == pytest.approx(1.0)
    assert rebuilt_info["preserved"] is False
    assert rebuilt_score == 0.0
    # The seed is the unedited document, so it was never going to score anyway; what this pins is
    # that the rebuild is zeroed by the preservation check rather than by the rules.
    assert kept_score == 0.0


def test_the_reward_path_refuses_a_task_with_no_seed():
    """Fail closed: a task that ships no seed must not score as if the check had passed."""
    from uni_agent.tasks.office_rl.reward import compute_reward

    pandas = pytest.importorskip("pandas")
    if not POOL.is_file():
        pytest.skip(f"seed pool {POOL} is not available")
    frame = pandas.read_parquet(POOL)
    metadata = dict(frame.iloc[0]["extra_info"]["tools_kwargs"]["task"]["metadata"])
    seed = base64.b64decode(metadata["seed_files"][0]["content_b64"])
    metadata["seed_files"] = []

    with pytest.raises(KeyError, match="ships no seed"):
        compute_reward(seed, metadata)


@pytest.mark.parametrize(
    "artifact",
    [b"not a package at all", b"PK\x03\x04 torn partway through the first entry"],
    ids=["not-a-zip", "torn-zip"],
)
def test_the_reward_path_scores_an_unreadable_submission_zero_rather_than_raising(artifact):
    """A metric error is a zero with the same info fields as any other score, not a crash."""
    import json

    from uni_agent.tasks.office_rl.reward import compute_reward

    seed = _sheet('<c r="A1" t="inlineStr"><is><t>seed text</t></is></c>')
    task = {
        "rules": {"Excel": {"groups": [{"full_score": 1.0, "logic": "AND", "rules": [
            {"name": "excel_cell_text", "id": "g1", "error_message": "x",
             "params": {"sheet": "Sheet1", "cell": "A1", "expected": "seed text"}},
        ]}]}},
        "target_files": {"Excel": {"name": "a.xlsx"}},
    }
    metadata = {
        "instance_id": "unreadable-submission",
        "app": "Excel",
        "target_name": "a.xlsx",
        "seed_files": [{"name": "a.xlsx", "content_b64": base64.b64encode(seed).decode()}],
        "officerl_rules_task_json": json.dumps(task),
    }

    score, info = compute_reward(artifact, metadata)

    assert score == 0.0
    assert info["metric_error"] is True
    assert info["resolved"] is False
    assert info["preserved"] is None
    assert info["content_retention"] is None
    assert info["officerl_rules_report"]["metric_error"] is True
