"""Schema validation of edited packages: what counts as an error, and what an edit introduced."""

from __future__ import annotations

import io
import zipfile

from officerl_rules.ooxml_schema import new_errors, part_errors

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def document(body: str, extra_ns: str = "", root_attrs: str = "") -> bytes:
    return (
        f'<w:document xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:wps="{WPS}" '
        f'xmlns:mc="{MC}" {extra_ns} {root_attrs}><w:body>{body}</w:body></w:document>'
    ).encode()


def package(xml: bytes) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr("word/document.xml", xml)
    return out.getvalue()


PARAGRAPH = '<w:p><w:pPr>{}</w:pPr><w:r><w:t xml:space="preserve">Text</w:t></w:r></w:p>'
IN_ORDER = PARAGRAPH.format('<w:keepNext/><w:spacing w:before="120"/>')
OUT_OF_ORDER = PARAGRAPH.format('<w:spacing w:before="120"/><w:keepNext/>')


def wsp(children: str) -> str:
    """One inline drawing holding a Word shape with the given children."""
    return (
        '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>'
        '<wp:docPr id="1" name="Shape 1"/><a:graphic><a:graphicData '
        f'uri="{WPS}"><wps:wsp>{children}</wps:wsp></a:graphicData></a:graphic></wp:inline>'
        "</w:drawing></w:r></w:p>"
    )


VALID_WSP = wsp(
    '<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/>'
    '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/>'
)
# A PowerPoint shape's structure written inside a Word shape, and no bodyPr.
POWERPOINT_WSP = wsp(
    '<wps:nvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
)


def test_a_valid_part_has_no_errors():
    assert part_errors(document(IN_ORDER)) == []


def test_children_out_of_their_sequence_are_an_error():
    errors = part_errors(document(OUT_OF_ORDER))
    assert errors and "keepNext" in errors[0]


def test_a_root_the_bundle_has_no_schema_for_is_not_judged():
    assert part_errors(b'<x:foo xmlns:x="urn:example:unknown"/>') is None


def test_a_word_shape_is_held_to_its_own_structure():
    assert part_errors(document(VALID_WSP)) == []
    assert any("nvSpPr" in error for error in part_errors(document(POWERPOINT_WSP)))


def test_an_alternate_content_is_judged_by_the_branch_a_consumer_would_take():
    understood = f'<mc:AlternateContent><mc:Choice Requires="wps">{VALID_WSP}</mc:Choice></mc:AlternateContent>'
    assert part_errors(document(understood)) == []
    broken_choice = f'<mc:AlternateContent><mc:Choice Requires="wps">{POWERPOINT_WSP}</mc:Choice></mc:AlternateContent>'
    assert part_errors(document(broken_choice))
    # A Choice requiring a namespace with no schema here gives way to the Fallback.
    unknown_choice = (
        '<mc:AlternateContent><mc:Choice Requires="w14"><w:p><w14:anything/></w:p></mc:Choice>'
        f"<mc:Fallback>{IN_ORDER}</mc:Fallback></mc:AlternateContent>"
    )
    assert part_errors(document(unknown_choice, extra_ns=f'xmlns:w14="{W14}"')) == []


def test_an_ignorable_namespace_is_dropped_and_leaves_plain_attributes_alone():
    body = f'<w:p w14:paraId="1A2B3C4D"><w:pPr><w:spacing w:before="120"/></w:pPr></w:p>{IN_ORDER}'
    assert part_errors(document(body, extra_ns=f'xmlns:w14="{W14}"', root_attrs='mc:Ignorable="w14 wp14"')) == []


def test_an_undeclared_extension_inside_graphic_data_is_out_of_scope():
    body = (
        '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="x"/>'
        '<a:graphic><a:graphicData uri="urn:ext"><ext:thing xmlns:ext="urn:example:ext"/>'
        "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"
    )
    assert part_errors(document(body)) == []


def test_what_excel_and_the_libraries_write_is_not_an_error():
    sheet = (
        f'<worksheet xmlns="{S}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is>'
        '<t xml:space="preserve"> padded </t></is></c></row></sheetData></worksheet>'
    ).encode()
    assert part_errors(sheet) == []


def test_an_edit_is_charged_only_with_the_errors_it_introduced():
    seed = package(document(OUT_OF_ORDER))
    assert new_errors(seed, seed) == {}
    assert new_errors(seed, package(document(OUT_OF_ORDER + IN_ORDER))) == {}
    introduced = new_errors(seed, package(document(OUT_OF_ORDER + OUT_OF_ORDER)))
    assert list(introduced) == ["word/document.xml"] and len(introduced["word/document.xml"]) == 1
