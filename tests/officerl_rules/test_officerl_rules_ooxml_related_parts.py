import io
import zipfile

from officerl_rules.engine import ScoreContext, evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import OpenXmlPackage

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def shared_strings(text: str) -> str:
    return f'<sst xmlns="{MAIN}" count="1" uniqueCount="1"><si><t>{text}</t></si></sst>'


def workbook(strings_target: str | None, parts: dict[str, str]) -> OpenXmlPackage:
    """A one-sheet workbook whose A1 shows shared string 0, read from ``strings_target``."""
    strings = (
        f'<Relationship Id="rId2" Type="{REL}/sharedStrings" Target="{strings_target}"/>'
        if strings_target
        else ""
    )
    files = {
        "_rels/.rels": (
            f'<Relationships xmlns="{PACKAGE_REL}">'
            f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        ),
        "xl/workbook.xml": (
            f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
            '<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{PACKAGE_REL}">'
            f'<Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/>'
            f"{strings}</Relationships>"
        ),
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{MAIN}"><sheetData><row r="1">'
            '<c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>'
        ),
        **parts,
    }
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, text in files.items():
            archive.writestr(name, text)
    return OpenXmlPackage(buffer.getvalue())


def shows(doc: OpenXmlPackage, text: str) -> bool:
    rule = RuleDefinition(
        "excel_cell_text_exact", {"sheet": "Sheet1", "addresses": "A1", "expected_texts": [text]}, id="t", error_message="t"
    )
    return evaluate_rule("Excel", doc, rule, ScoreContext("/tmp", {})).passed


def test_a_part_is_the_one_its_relationship_names_not_the_one_bearing_the_usual_name() -> None:
    # The workbook draws its strings from the part it relates; the usual name holds text nobody sees.
    doc = workbook(
        "strings/shown.xml",
        {"xl/strings/shown.xml": shared_strings("Old title"), "xl/sharedStrings.xml": shared_strings("New title")},
    )
    assert shows(doc, "Old title")
    assert not shows(doc, "New title")
    assert doc.canonical_name("xl/sharedStrings.xml") == "xl/strings/shown.xml"


def test_a_part_the_main_part_does_not_relate_is_found_by_its_usual_name() -> None:
    doc = workbook(None, {"xl/sharedStrings.xml": shared_strings("Title")})
    assert shows(doc, "Title")
    assert doc.canonical_name("xl/sharedStrings.xml") == "xl/sharedStrings.xml"


def test_a_related_part_the_package_lacks_is_absent() -> None:
    doc = workbook("missing.xml", {"xl/sharedStrings.xml": shared_strings("Title")})
    assert doc.canonical_name("xl/sharedStrings.xml") is None
    assert not shows(doc, "Title")


def test_an_unrelated_styles_part_is_absent_while_unrelated_shared_strings_are_read() -> None:
    # LibreOffice still reads xl/sharedStrings.xml by name but leaves the cells unformatted.
    styles = f'<styleSheet xmlns="{MAIN}"><cellXfs count="1"><xf numFmtId="10"/></cellXfs></styleSheet>'
    doc = workbook(None, {"xl/sharedStrings.xml": shared_strings("Title"), "xl/styles.xml": styles})
    assert doc.canonical_name("xl/sharedStrings.xml") == "xl/sharedStrings.xml"
    assert doc.canonical_name("xl/styles.xml") is None
    assert doc.xml("xl/styles.xml") is None


WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PRESENTATION = "http://schemas.openxmlformats.org/presentationml/2006/main"


def package(files: dict[str, str]) -> OpenXmlPackage:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, text in files.items():
            archive.writestr(name, text)
    return OpenXmlPackage(buffer.getvalue())


def numbered_document(related: bool) -> OpenXmlPackage:
    """A paragraph numbered "1." by word/numbering.xml, which the document may not relate."""
    numbering = (
        f'<w:numbering xmlns:w="{WORD}"><w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0">'
        '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'
        '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num></w:numbering>'
    )
    relationship = (
        f'<Relationship Id="rId1" Type="{REL}/numbering" Target="numbering.xml"/>' if related else ""
    )
    return package({
        "word/document.xml": (
            f'<w:document xmlns:w="{WORD}"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/>'
            '<w:numId w:val="7"/></w:numPr></w:pPr><w:r><w:t>Begin here.</w:t></w:r></w:p></w:body></w:document>'
        ),
        "word/_rels/document.xml.rels": f'<Relationships xmlns="{PACKAGE_REL}">{relationship}</Relationships>',
        "word/numbering.xml": numbering,
        "word/styles.xml": f'<w:styles xmlns:w="{WORD}"/>',
        "word/settings.xml": f'<w:settings xmlns:w="{WORD}"/>',
    })


def test_a_numbering_part_the_document_does_not_relate_numbers_nothing() -> None:
    # Word and LibreOffice show no list label when the document relates no numbering part.
    rule = RuleDefinition(
        "word_paragraph_numbering",
        {"text": "Begin here.", "occurrence": 1, "number_format": "decimal", "level_text": ["%1."]},
        id="t", error_message="t",
    )
    assert evaluate_rule("Word", numbered_document(True), rule, ScoreContext("/tmp", {})).passed
    unrelated = numbered_document(False)
    assert not evaluate_rule("Word", unrelated, rule, ScoreContext("/tmp", {})).passed
    for part in ("word/numbering.xml", "word/styles.xml", "word/settings.xml"):
        assert unrelated.canonical_name(part) is None


def test_unrelated_presentation_properties_are_absent_but_comment_authors_are_read_by_name() -> None:
    # LibreOffice always looks the comment authors up as ppt/commentAuthors.xml.
    doc = package({
        "ppt/presentation.xml": f'<p:presentation xmlns:p="{PRESENTATION}"/>',
        "ppt/_rels/presentation.xml.rels": f'<Relationships xmlns="{PACKAGE_REL}"/>',
        "ppt/presProps.xml": f'<p:presentationPr xmlns:p="{PRESENTATION}"><p:showPr loop="1"/></p:presentationPr>',
        "ppt/commentAuthors.xml": f'<p:cmAuthorLst xmlns:p="{PRESENTATION}"/>',
    })
    assert doc.canonical_name("ppt/presProps.xml") is None
    assert doc.canonical_name("ppt/commentAuthors.xml") == "ppt/commentAuthors.xml"
