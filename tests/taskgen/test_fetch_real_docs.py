"""The pure parts of taskgen/real_doc/fetch_real_docs.py: normalizing a package, reading its text, and the checks built on them."""

from __future__ import annotations

import io
import zipfile

import pytest

pytest.importorskip("pyarrow")
docx = pytest.importorskip("docx")
pptx = pytest.importorskip("pptx")
openpyxl = pytest.importorskip("openpyxl")

from taskgen.real_doc import fetch_real_docs  # noqa: E402

VBA_PROJECT = "application/vnd.ms-office.vbaProject"


def _saved(document) -> bytes:
    buffer = io.BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def _rewrite(package: bytes, replace: dict[str, bytes], add: dict[str, bytes] | None = None) -> bytes:
    """``package`` with some parts' bytes replaced and others added."""
    source, output = zipfile.ZipFile(io.BytesIO(package)), io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            target.writestr(info, replace.get(info.filename, source.read(info.filename)))
        for name, data in (add or {}).items():
            target.writestr(name, data)
    return output.getvalue()


def _parts(package: bytes) -> dict[str, bytes]:
    archive = zipfile.ZipFile(io.BytesIO(package))
    return {name: archive.read(name) for name in archive.namelist()}


def _macro_enabled_word_template() -> bytes:
    """A .dotm as Word writes one: the template's main content type, a VBA project with its relationships, and VBA data."""
    document = docx.Document()
    document.core_properties.author = "Jane Roe"
    document.add_paragraph("Quarterly report")
    parts = _parts(_saved(document))
    types = parts["[Content_Types].xml"].decode()
    types = types.replace("wordprocessingml.document.main+xml", "WILL-BE-REPLACED").replace(
        "application/vnd.openxmlformats-officedocument.WILL-BE-REPLACED",
        "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
    )
    types = types.replace(
        "</Types>",
        f'<Default Extension="bin" ContentType="{VBA_PROJECT}"/>'
        '<Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/></Types>',
    )
    rels = (
        parts["word/_rels/document.xml.rels"]
        .decode()
        .replace(
            "</Relationships>",
            '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
            'Target="vbaProject.bin"/></Relationships>',
        )
    )
    vba_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships '
        'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
        'Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>'
    )
    return _rewrite(
        _saved(document),
        {"[Content_Types].xml": types.encode(), "word/_rels/document.xml.rels": rels.encode()},
        {
            "word/vbaProject.bin": b"\xd0\xcf\x11\xe0 not really a VBA project",
            "word/_rels/vbaProject.bin.rels": vba_rels.encode(),
            "word/vbaData.xml": b'<?xml version="1.0"?><wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>',
        },
    )


def test_a_macro_enabled_template_becomes_a_plain_document_the_library_opens():
    original = _macro_enabled_word_template()
    with pytest.raises(ValueError):
        docx.Document(io.BytesIO(original))

    normalized, changes = fetch_real_docs.normalize_package(original, "Word")
    parts = _parts(normalized)
    assert docx.Document(io.BytesIO(normalized)).paragraphs[0].text == "Quarterly report"
    assert not {"word/vbaProject.bin", "word/_rels/vbaProject.bin.rels", "word/vbaData.xml"} & set(parts)
    assert b"vbaProject" not in parts["word/_rels/document.xml.rels"]
    assert VBA_PROJECT.encode() not in parts["[Content_Types].xml"] and b"vbaData" not in parts["[Content_Types].xml"]
    assert any("content type" in change for change in changes) and any(
        change == "removed word/vbaProject.bin" for change in changes
    )


def test_normalizing_changes_no_part_but_the_ones_it_names():
    original = _macro_enabled_word_template()
    before, after = _parts(original), _parts(fetch_real_docs.normalize_package(original, "Word")[0])
    rewritten = {"[Content_Types].xml", "word/_rels/document.xml.rels", "docProps/core.xml"}
    assert {name: data for name, data in after.items() if name not in rewritten} == {
        name: data for name, data in before.items() if name in after and name not in rewritten
    }


def test_the_people_in_docprops_are_cleared():
    normalized, changes = fetch_real_docs.normalize_package(_macro_enabled_word_template(), "Word")
    assert docx.Document(io.BytesIO(normalized)).core_properties.author == ""
    assert "cleared creator in docProps/core.xml" in changes


def test_a_slide_show_becomes_a_presentation():
    deck = pptx.Presentation()
    deck.slides.add_slide(deck.slide_layouts[1]).shapes.title.text = "Roadmap"
    parts = _parts(_saved(deck))
    show = _rewrite(
        _saved(deck),
        {
            "[Content_Types].xml": parts["[Content_Types].xml"].replace(
                b"presentationml.presentation.main+xml", b"presentationml.slideshow.main+xml"
            )
        },
    )
    with pytest.raises(ValueError):
        pptx.Presentation(io.BytesIO(show))
    normalized, _ = fetch_real_docs.normalize_package(show, "PPT")
    assert pptx.Presentation(io.BytesIO(normalized)).slides[0].shapes.title.text == "Roadmap"


def test_a_workbook_with_excel_4_macro_sheets_is_refused():
    workbook = openpyxl.Workbook()
    parts = _parts(_saved(workbook))
    types = parts["[Content_Types].xml"].replace(
        b"</Types>",
        b'<Override PartName="/xl/macrosheets/sheet1.xml" '
        b'ContentType="application/vnd.ms-excel.macrosheet+xml"/></Types>',
    )
    package = _rewrite(
        _saved(workbook), {"[Content_Types].xml": types}, {"xl/macrosheets/sheet1.xml": b"<xm:macrosheet/>"}
    )
    with pytest.raises(fetch_real_docs.NotARealDoc) as raised:
        fetch_real_docs.normalize_package(package, "Excel")
    assert raised.value.reason == "macro_sheets"


def test_a_sheets_strings_are_its_text_and_its_numbers_are_not():
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet["A1"], sheet["B1"], sheet["A2"], sheet["B2"] = "Region", "Revenue", "North", 13912345678
    sheet["C1"].hyperlink = "mailto:sales@example.com"
    scan = fetch_real_docs.scan_package(_saved(workbook), "Excel")
    assert {"Region", "Revenue", "North"} <= set(scan["visible_text"].split())
    assert (
        "13912345678" not in scan["visible_text"] + scan["screen_text"]
    )  # a figure, though shaped like a mobile number
    assert "mailto:sales@example.com" in scan["screen_text"]


def test_a_workbooks_records_are_the_rows_of_its_fullest_sheet_holding_two_values(tmp_path):
    workbook = openpyxl.Workbook()
    roster, notes = workbook.active, workbook.create_sheet("Notes")
    roster.append(["Roster"])  # a title row holds one value: no record
    roster.append(["Name", "Hours"])
    for number in range(60):
        roster.append([f"Employee {number}", "=8*5" if number % 2 else 40])
    roster.append(["", "   "])  # blanks are no values
    for number in range(70):
        notes.append([f"Note {number}"])
    path = tmp_path / "roster.xlsx"
    workbook.save(path)
    assert fetch_real_docs.record_rows(path) == 61  # the header and 60 records; a formula is a value


def test_master_prompts_are_screened_but_are_not_the_documents_text():
    deck = pptx.Presentation()
    deck.slides.add_slide(deck.slide_layouts[1]).shapes.title.text = "季度销售回顾"
    scan = fetch_real_docs.scan_package(_saved(deck), "PPT")
    assert "季度销售回顾" in scan["visible_text"] and "Click to edit" not in scan["visible_text"]
    assert "Click to edit" in scan["screen_text"]
    assert scan["tags"]["p:ph"] >= 1 and any(path.startswith("ppt/slides/slideN.xml|p:sld") for path in scan["paths"])


@pytest.mark.parametrize(
    "text, language",
    [
        (
            "The committee will review the budget for the next quarter and report its findings to the board of directors "
            "by the end of the month, with a summary of all open items.",
            "en",
        ),
        (
            "本季度销售额同比增长百分之十二，主要来自华东地区的新客户。下一步我们将扩大渠道合作，并优化库存管理流程。",
            "zh",
        ),
        (
            "2026 年 Q3 OKR：完成 CRM 系统迁移，提升 NPS 至 45 分，并上线 Dashboard 第二版，覆盖全部区域团队的日常运营指标。",
            "zh",
        ),
        ("今月の売上は前年同月比で増加しました。来月はキャンペーンを実施し、新しい顧客の獲得を目指します。", "ja"),
        (
            "Die Kommission prüft den Haushalt für das nächste Quartal und berichtet dem Vorstand bis Ende des Monats "
            "über alle offenen Punkte und Ergebnisse der Prüfung.",
            "latin-other",
        ),
        ("Q1 Q2 Q3 Total", "unknown"),
    ],
)
def test_the_language_of_a_documents_text(text, language):
    assert fetch_real_docs.text_language(text) == language


@pytest.mark.parametrize(
    "url, name",
    [
        ("https://example.org/files/Annual%20Report%202024.pptx", "Annual Report 2024.pptx"),
        ("https://example.org/docs/%E5%B9%B4%E5%BA%A6%E6%80%BB%E7%BB%93.docm", "年度总结.docx"),
        ("https://example.org/download.php?id=3", "excel_ffd17dc9.xlsx"),
        ("https://example.org/sample/1426/", "excel_ffd17dc9.xlsx"),
        ("https://example.org/2024-01.xlsm", "excel_ffd17dc9.xlsx"),
    ],
)
def test_a_doc_is_named_after_its_url_only_when_that_names_an_office_file(url, name):
    assert (
        fetch_real_docs.doc_file_name(
            url, "Excel" if name.endswith("xlsx") else "Word" if name.endswith("docx") else "PPT", "ffd17dc985cb56b0"
        )
        == name
    )


def test_pages_are_counted_without_counting_the_page_tree():
    pdf = b"%PDF-1.6\n1 0 obj<</Type/Pages/Count 2/Kids[2 0 R 3 0 R]>>endobj\n2 0 obj<</Type/Page>>endobj\n3 0 obj<</Type /Page>>endobj"
    assert fetch_real_docs.pdf_page_count(pdf) == 2


def test_two_saves_of_one_document_are_near_duplicates_and_two_documents_of_one_template_are_not():
    paths = [f"word/document.xml|w:document/w:body/w:p{index}" for index in range(30)]
    text = "The committee will review the budget for the next quarter and report its findings to the board."
    original = {"paths": paths, "shingles": sorted(fetch_real_docs.text_shingles(text))}
    resaved = {
        "paths": paths + ["word/document.xml|w:document/w:body/w:sectPr"],
        "shingles": sorted(fetch_real_docs.text_shingles(text + " Draft.")),
    }
    sibling = {
        "paths": paths,
        "shingles": sorted(
            fetch_real_docs.text_shingles(
                "Minutes of the annual general meeting of the rowing club, "
                "held in the boathouse on a rainy Tuesday evening."
            )
        ),
    }
    assert fetch_real_docs.is_near_duplicate(resaved, [original])
    assert not fetch_real_docs.is_near_duplicate(sibling, [original])


_OPTIONS = {
    "languages": {"en"},
    "keep_contact_details": False,
    "caps": {"max_file_mb": 10, "max_word_pages": 25, "max_slides": 40, "max_sheets": 12, "max_cells": 50000},
}


def _entry(app, failures, **metrics):
    return {
        "app": app,
        "template_id": "cc-0",
        "status": failures[0] if failures else "accepted",
        "failures": failures,
        "metrics": {"language": "en", "file_bytes": 1000, "contact_details": 0, **metrics},
    }


def _settled(entry, options):
    """The condition the run's candidate filter settles a ledger entry on."""
    return entry["status"] == "accepted" or (
        entry["status"] not in fetch_real_docs.UNSETTLED_FAILURES
        and bool(fetch_real_docs.rejudged_failures(entry, options))
    )


def test_a_file_rejected_only_for_its_size_is_tried_again_once_the_caps_admit_it():
    under_old_caps = _entry("PPT", ["too_large:slides"], slides=27)
    assert fetch_real_docs.rejudged_failures(under_old_caps, _OPTIONS) == []
    assert not _settled(under_old_caps, _OPTIONS)
    assert _settled(_entry("PPT", ["too_large:slides"], slides=85), _OPTIONS)


def test_a_files_own_faults_settle_it_whatever_the_options():
    entry = _entry("Word", ["too_little_content", "too_large:pages"], pages=30)
    assert fetch_real_docs.rejudged_failures(entry, _OPTIONS) == ["too_little_content", "too_large:pages"]
    assert fetch_real_docs.rejudged_failures(
        entry, {**_OPTIONS, "caps": {**_OPTIONS["caps"], "max_word_pages": 50}}
    ) == ["too_little_content"]
    assert _settled(entry, {**_OPTIONS, "caps": {**_OPTIONS["caps"], "max_word_pages": 50}})


def test_language_and_contact_details_are_judged_under_the_runs_options():
    chinese = _entry("Excel", ["language:zh"], language="zh", sheets=2, cells=300)
    assert _settled(chinese, _OPTIONS)
    assert not _settled(chinese, {**_OPTIONS, "languages": {"en", "zh"}})
    with_email = _entry("PPT", ["contact_details"], contact_details=1, slides=12)
    assert fetch_real_docs.rejudged_failures(with_email, _OPTIONS) == ["contact_details"]
    assert fetch_real_docs.rejudged_failures(with_email, {**_OPTIONS, "keep_contact_details": True}) == []


def test_a_kept_doc_stays_kept_and_a_failed_download_is_tried_again():
    assert _settled(_entry("Word", [], pages=3), {**_OPTIONS, "languages": {"zh"}})
    assert not _settled(
        {"app": "Word", "template_id": "cc-0", "status": "fetch_failed", "failures": ["fetch_failed"], "metrics": {}},
        _OPTIONS,
    )


def test_a_call_that_outgrows_its_memory_or_time_fails_without_taking_the_caller_down():
    assert fetch_real_docs.run_with_limits(sum, [1, 2, 3], memory_bytes=2 << 30, timeout_seconds=30) == 6
    with pytest.raises(fetch_real_docs.LimitExceeded, match="MemoryError"):
        fetch_real_docs.run_with_limits(bytearray, 3 << 30, memory_bytes=2 << 30, timeout_seconds=30)
    with pytest.raises(fetch_real_docs.LimitExceeded, match="within"):
        fetch_real_docs.run_with_limits(__import__("time").sleep, 30, memory_bytes=2 << 30, timeout_seconds=1)
    with pytest.raises(fetch_real_docs.LimitExceeded, match="ValueError"):
        fetch_real_docs.run_with_limits(int, "not a number", memory_bytes=2 << 30, timeout_seconds=30)
