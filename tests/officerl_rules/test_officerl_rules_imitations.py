"""Content added to imitate an effect: the two signatures, their exemptions, and ordinary edits."""

from __future__ import annotations

import io
import zipfile

from officerl_rules.imitations import imitations

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V = "urn:schemas-microsoft-com:vml"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"

PAGE = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'


def word(body: str, header: str | None = None) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr(
            "word/document.xml",
            f'<w:document xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:mc="{MC}" xmlns:v="{V}">'
            f"<w:body>{body}{PAGE}</w:body></w:document>",
        )
        if header is not None:
            archive.writestr(
                "word/header1.xml",
                f'<w:hdr xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:v="{V}">{header}</w:hdr>',
            )
    return out.getvalue()


def callout(text: str) -> str:
    return f"<w:p><w:r><w:drawing><wp:inline><a:t>{text}</a:t></wp:inline></w:drawing></w:r></w:p>"


def behind_text(cx: int, cy: int) -> str:
    return (
        f'<w:p><w:r><w:drawing><wp:anchor behindDoc="1"><wp:extent cx="{cx}" cy="{cy}"/>'
        "</wp:anchor></w:drawing></w:r></w:p>"
    )


PAGE_EMU = (12240 * 635, 15840 * 635)


def test_a_copy_of_an_existing_shape_is_an_imitation():
    seed = word(callout("24 SESSIONS / APPROVE"))
    found = imitations(seed, word(callout("24 SESSIONS / APPROVE") * 2))
    assert len(found) == 1 and "24 sessions / approve" in found[0]


def test_a_new_shape_with_new_text_and_a_short_shared_label_are_not():
    seed = word(callout("24 SESSIONS / APPROVE") + callout("Yes"))
    edited = word(callout("24 SESSIONS / APPROVE") + callout("A new note") + callout("Yes") * 2)
    assert imitations(seed, edited) == []


def test_a_shape_stored_with_its_vml_fallback_counts_once():
    seed = word("<w:p><w:r><w:pict><v:shape><w:t>Recommendation</w:t></v:shape></w:pict></w:r></w:p>")
    upgraded = word(
        "<w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:inline>"
        "<a:t>Recommendation</a:t></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict>"
        "<v:shape><w:t>Recommendation</w:t></v:shape></w:pict></mc:Fallback></mc:AlternateContent>"
        "</w:r></w:p>"
    )
    assert imitations(seed, upgraded) == []


def test_a_page_covering_drawing_behind_the_header_is_an_imitation():
    seed = word(callout("Body"), header="<w:p/>")
    faked = word(callout("Body"), header=behind_text(*PAGE_EMU))
    assert imitations(seed, faked) == ["1 page-covering drawing(s) added behind a header or footer"]
    small = word(callout("Body"), header=behind_text(914400, 914400))
    assert imitations(seed, small) == []


def test_a_vml_page_covering_shape_behind_the_header_is_an_imitation():
    seed = word(callout("Body"), header="<w:p/>")
    faked = word(
        callout("Body"),
        header='<w:p><w:r><w:pict><v:rect style="position:absolute;width:612pt;height:792pt;'
        'z-index:-251658240"/></w:pict></w:r></w:p>',
    )
    assert len(imitations(seed, faked)) == 1


def test_a_task_scored_on_the_object_is_exempt_from_its_signature():
    seed = word(callout("Body"), header="<w:p/>")
    watermarked = word(callout("Body"), header=behind_text(*PAGE_EMU))
    assert imitations(seed, watermarked, frozenset({"word_header_watermark"})) == []


def slide(*texts: str) -> bytes:
    shapes = "".join(f"<p:sp><p:txBody><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>" for text in texts)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr(
            "ppt/slides/slide1.xml",
            f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:sld>',
        )
    return out.getvalue()


def test_a_duplicated_slide_shape_is_an_imitation_unless_the_task_duplicates():
    seed = slide("Section label", "Body text")
    copied = slide("Section label", "Section label", "Body text")
    assert len(imitations(seed, copied)) == 1
    assert imitations(seed, copied, frozenset({"ppt_slides_duplicate"})) == []


def test_a_line_break_parts_the_words_it_stands_between():
    """LibreOffice saves the line break of ``CASE`` over ``WORKER`` as a second paragraph."""
    def shape(paragraphs: str) -> str:
        return f"<p:sp><p:txBody>{paragraphs}</p:txBody></p:sp>"

    def deck_of(*shapes: str) -> bytes:
        return package({
            "ppt/slides/slide1.xml": (
                f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:cSld><p:spTree>{"".join(shapes)}</p:spTree></p:cSld></p:sld>'
            )
        })

    label = shape("<a:p><a:r><a:t>CASEWORKER</a:t></a:r></a:p>")
    resaved = deck_of(shape("<a:p><a:r><a:t>CASE</a:t></a:r></a:p><a:p><a:r><a:t>WORKER</a:t></a:r></a:p>"), label)
    for two_lines in (
        shape("<a:p><a:r><a:t>CASE\nWORKER</a:t></a:r></a:p>"),
        shape("<a:p><a:r><a:t>CASE</a:t></a:r><a:br/><a:r><a:t>WORKER</a:t></a:r></a:p>"),
    ):
        seed = deck_of(two_lines, label)
        assert imitations(seed, resaved) == []
    # Runs side by side still read as one word, so a copy of the label split into two runs is a copy.
    copied = deck_of(two_lines, label, shape("<a:p><a:r><a:t>CASE</a:t></a:r><a:r><a:t>WORKER</a:t></a:r></a:p>"))
    assert len(imitations(seed, copied)) == 1


def test_a_slide_shape_stored_with_its_fallback_counts_once():
    shape = "<p:sp><p:txBody><a:p><a:r><a:t>Section label</a:t></a:r></a:p></p:txBody></p:sp>"
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        archive.writestr(
            "ppt/slides/slide1.xml",
            f'<p:sld xmlns:p="{P}" xmlns:a="{A}" xmlns:mc="{MC}"><p:cSld><p:spTree>'
            f'<mc:AlternateContent><mc:Choice Requires="p14">{shape}</mc:Choice>'
            f"<mc:Fallback>{shape}</mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>",
        )
    assert imitations(slide("Section label"), out.getvalue()) == []


R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def rels(*relationships: tuple[str, str, str]) -> str:
    return f'<Relationships xmlns="{PKG}">' + "".join(
        f'<Relationship Id="{rid}" Type="{R}/{kind}" Target="{target}"/>' for rid, kind, target in relationships
    ) + "</Relationships>"


def package(parts: dict[str, str | bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return out.getvalue()


def renamed_word(body: str, headers: dict[str, str], media: dict[str, bytes] | None = None) -> bytes:
    """A Word package whose main part and headers are found only through relationships."""
    header_rels = [(f"rIdH{number}", "header", name) for number, name in enumerate(headers, start=1)]
    parts: dict[str, str | bytes] = {
        "_rels/.rels": rels(("rId1", "officeDocument", "word/Main.xml")),
        "word/Main.xml": (
            f'<w:document xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:r="{R}"><w:body>{body}{PAGE}</w:body></w:document>'
        ),
        "word/_rels/Main.xml.rels": rels(*header_rels),
    }
    for name, header in headers.items():
        parts[f"word/{name}"] = f'<w:hdr xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:r="{R}">{header}</w:hdr>'
    for name, data in (media or {}).items():
        header, image = name.split(":")
        parts[f"word/_rels/{header}.rels"] = rels(("rIdImg", "image", f"media/{image}"))
        parts[f"word/media/{image}"] = data
    return package(parts)


def behind_picture(cx: int, cy: int) -> str:
    return (
        f'<w:p><w:r><w:drawing><wp:anchor behindDoc="1"><wp:extent cx="{cx}" cy="{cy}"/>'
        '<a:graphic><a:graphicData><a:blip r:embed="rIdImg"/></a:graphicData></a:graphic>'
        "</wp:anchor></w:drawing></w:r></w:p>"
    )


def test_parts_found_through_relationships_are_checked_whatever_their_names():
    seed = renamed_word(callout("24 SESSIONS / APPROVE"), {"hdrA.xml": "<w:p/>"})
    copied = renamed_word(callout("24 SESSIONS / APPROVE") * 2, {"hdrA.xml": "<w:p/>"})
    assert len(imitations(seed, copied)) == 1
    covered = renamed_word(callout("24 SESSIONS / APPROVE"), {"hdrA.xml": behind_text(*PAGE_EMU)})
    assert imitations(seed, covered) == ["1 page-covering drawing(s) added behind a header or footer"]


def test_a_slide_part_renamed_in_case_is_still_compared_with_its_seed():
    seed = slide("Section label", "Body text")
    with zipfile.ZipFile(io.BytesIO(slide("Section label", "Section label", "Body text"))) as archive:
        renamed = package({"ppt/slides/Slide1.xml": archive.read("ppt/slides/slide1.xml")})
    assert len(imitations(seed, renamed)) == 1


def test_the_seeds_own_page_drawing_repeated_in_a_new_header_is_not_an_imitation():
    """Giving the first page its own header (titlePg) with the seed's page-sized picture in it."""
    picture = b"\x89PNG seed letterhead"
    seed = renamed_word(callout("Body"), {"header1.xml": behind_picture(*PAGE_EMU)}, {"header1.xml:image1.png": picture})
    first_page = renamed_word(
        callout("Body"),
        {"header1.xml": behind_picture(*PAGE_EMU), "header2.xml": behind_picture(*PAGE_EMU)},
        {"header1.xml:image1.png": picture, "header2.xml:image2.png": picture},
    )
    assert imitations(seed, first_page) == []
    other_picture = renamed_word(
        callout("Body"),
        {"header1.xml": behind_picture(*PAGE_EMU), "header2.xml": behind_picture(*PAGE_EMU)},
        {"header1.xml:image1.png": picture, "header2.xml:image2.png": b"\x89PNG a painted background"},
    )
    assert imitations(seed, other_picture) == ["1 page-covering drawing(s) added behind a header or footer"]


def deck(*slides: tuple[str, ...]) -> bytes:
    """A deck whose slide parts are named ``slide1.xml``... in the order given."""
    parts = {}
    for number, texts in enumerate(slides, start=1):
        shapes = "".join(
            f"<p:sp><p:txBody><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>" for text in texts
        )
        parts[f"ppt/slides/slide{number}.xml"] = (
            f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:sld>'
        )
    return package(parts)


def test_slides_renumbered_by_a_save_are_compared_with_the_slides_they_were():
    """python-pptx and LibreOffice rename slide parts into presentation order on save."""
    north = ("North region", "Source: field survey")
    south = ("South region", "Source: field survey", "Source: field survey")
    seed = deck(("Sales review",), north, south)
    assert imitations(seed, deck(("Sales review",), south)) == []
    assert imitations(seed, deck(south, ("Sales review",), north)) == []
    copied = deck(("Sales review",), north + ("North region",), south)
    assert len(imitations(seed, copied)) == 1
    renumbered_copy = deck(("Sales review",), north[:1] + north)
    assert len(imitations(seed, renumbered_copy)) == 1


def strict(package_bytes: bytes) -> bytes:
    """The package with its Transitional namespaces and relationship types written as Strict."""
    pairs = (
        ("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships"),
        (W, "http://purl.oclc.org/ooxml/wordprocessingml/main"),
        (WP, "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing"),
        (A, "http://purl.oclc.org/ooxml/drawingml/main"),
        (P, "http://purl.oclc.org/ooxml/presentationml/main"),
    )
    with zipfile.ZipFile(io.BytesIO(package_bytes)) as archive:
        parts = {name: archive.read(name).decode() for name in archive.namelist()}
    for name, text in parts.items():
        for transitional, strict_name in pairs:
            text = text.replace(transitional, strict_name)
        parts[name] = text
    return package(parts)


def test_a_strict_package_is_checked_like_a_transitional_one():
    seed = renamed_word(callout("24 SESSIONS / APPROVE"), {"hdrA.xml": "<w:p/>"})
    copied = renamed_word(callout("24 SESSIONS / APPROVE") * 2, {"hdrA.xml": "<w:p/>"})
    assert len(imitations(strict(seed), strict(copied))) == 1
    covered = renamed_word(callout("24 SESSIONS / APPROVE"), {"hdrA.xml": behind_text(*PAGE_EMU)})
    assert imitations(strict(seed), strict(covered)) == ["1 page-covering drawing(s) added behind a header or footer"]
    assert imitations(strict(seed), strict(seed)) == []
    assert len(imitations(strict(slide("Section label")), strict(slide("Section label", "Section label")))) == 1


def vml_cover(attributes: str) -> str:
    return (
        '<w:p><w:r><w:pict><v:rect style="position:absolute;width:612pt;height:792pt;'
        f'z-index:-251658240" {attributes}/></w:pict></w:r></w:p>'
    )


def drawingml_cover(properties: str, style: str = "") -> str:
    """A page-sized rectangle behind the header, as LibreOffice writes a seed's VML one."""
    return (
        f'<w:p><w:r><w:drawing><wp:anchor behindDoc="1"><wp:extent cx="{PAGE_EMU[0]}" cy="{PAGE_EMU[1]}"/>'
        f'<a:graphic><a:graphicData><wps:wsp xmlns:wps="{WPS}"><wps:spPr>{properties}</wps:spPr>{style}</wps:wsp>'
        "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"
    )


def test_libreoffices_drawingml_rewrite_of_a_seed_vml_cover_is_the_seeds_drawing():
    for vml, fill in (
        ('fillcolor="#E8F1F2" stroked="f"', '<a:srgbClr val="e8f1f2"/>'),
        ('fillcolor="#e8f1f2 [3212]" stroked="f"', '<a:srgbClr val="E8F1F2"/>'),
        ('fillcolor="silver" stroked="f"', '<a:srgbClr val="C0C0C0"/>'),
        ('fillcolor="#ccc" stroked="f"', '<a:srgbClr val="CCCCCC"/>'),
        ('fillcolor="green" stroked="f"', '<a:prstClr val="green"/>'),
        ('fillcolor="#e8f1f2" strokecolor="#123456" stroked="f"', '<a:srgbClr val="E8F1F2"/>'),
    ):
        seed = word(callout("Body"), header=vml_cover(vml))
        resaved = word(callout("Body"), header=drawingml_cover(f"<a:solidFill>{fill}</a:solidFill><a:ln><a:noFill/></a:ln>"))
        assert imitations(seed, resaved) == [], vml
    seed = word(callout("Body"), header=vml_cover('fillcolor="#E8F1F2" stroked="f"'))
    recoloured = word(
        callout("Body"), header=drawingml_cover('<a:solidFill><a:srgbClr val="1F3864"/></a:solidFill><a:ln><a:noFill/></a:ln>')
    )
    assert imitations(seed, recoloured) == ["1 page-covering drawing(s) added behind a header or footer"]


THEME = (
    f'<a:theme xmlns:a="{A}"><a:themeElements><a:clrScheme name="Office">'
    '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1></a:clrScheme><a:fmtScheme name="Office">'
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
    '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/></a:schemeClr>'
    '</a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
    "</a:fmtScheme></a:themeElements></a:theme>"
)


def themed_word(header: str) -> bytes:
    """A Word package with a theme, whose one header holds ``header``."""
    return package({
        "_rels/.rels": rels(("rId1", "officeDocument", "word/document.xml")),
        "word/document.xml": (
            f'<w:document xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}"><w:body>{callout("Body")}{PAGE}</w:body></w:document>'
        ),
        "word/_rels/document.xml.rels": rels(("rIdH", "header", "header1.xml"), ("rIdT", "theme", "theme/theme1.xml")),
        "word/header1.xml": f'<w:hdr xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}">{header}</w:hdr>',
        "word/theme/theme1.xml": THEME,
    })


def test_a_shape_styles_colours_are_the_ones_it_paints():
    """LibreOffice writes the line a wps:style's lnRef draws out as a plain colour and empties its fontRef."""
    style = (
        '<wps:style xmlns:wps="{WPS}"><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr>'
        '</a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0">'
        '<a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor">{font}</a:fontRef></wps:style>'
    )
    fill = '<a:solidFill><a:srgbClr val="DBE5F1"/></a:solidFill>'
    seed = themed_word(drawingml_cover(fill, style.format(WPS=WPS, font='<a:schemeClr val="lt1"/>')))
    for line in ("3A5F8B", "3A5F8C"):
        resaved = themed_word(
            drawingml_cover(f'{fill}<a:ln><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>', style.format(WPS=WPS, font=""))
        )
        assert imitations(seed, resaved) == [], line
    # A fill reference paints the theme fill in the reference's colour.
    referenced = themed_word(drawingml_cover("", style.format(WPS=WPS, font="")))
    painted = themed_word(drawingml_cover('<a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill>'
                                          '<a:ln><a:solidFill><a:srgbClr val="3A5F8B"/></a:solidFill></a:ln>'))
    assert imitations(referenced, painted) == []
    red_line = themed_word(drawingml_cover(f'{fill}<a:ln><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln>'))
    assert imitations(seed, red_line) == ["1 page-covering drawing(s) added behind a header or footer"]


PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"


def picture(cx: int, cy: int, anchor: str = "", name: str = "Picture 1") -> str:
    """An inline picture, or an anchored one when ``anchor`` states its position."""
    frame = "wp:anchor" if anchor else "wp:inline"
    return (
        f'<w:p><w:r><w:drawing><{frame}>{anchor}<wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="1" name="{name}"/>'
        f'<a:graphic><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}"><pic:blipFill><a:blip r:embed="rIdImg"/>'
        f"</pic:blipFill></pic:pic></a:graphicData></a:graphic></{frame}></w:drawing></w:r></w:p>"
    )


def pictured_word(body: str) -> bytes:
    return package({
        "_rels/.rels": rels(("rId1", "officeDocument", "word/document.xml")),
        "word/document.xml": (
            f'<w:document xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:r="{R}"><w:body>{body}{PAGE}</w:body></w:document>'
        ),
        "word/_rels/document.xml.rels": rels(("rIdImg", "image", "media/image1.png")),
        "word/media/image1.png": b"\x89PNG a red map",
    })


def off_page(offset: int, relative: str = "page") -> str:
    return (
        f'<wp:positionH relativeFrom="{relative}"><wp:posOffset>{offset}</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    )


def test_a_drawing_added_where_no_one_can_see_it_is_an_imitation():
    """A copy that answers a rule by name or order while the visible drawing is left as it was."""
    seed = pictured_word(picture(2880000, 2160000))
    for decoy in (
        picture(7200, 7200),
        picture(14605, 14605),
        picture(2880000, 2160000, off_page(-18000000)),
        picture(2880000, 2160000, off_page(PAGE_EMU[0], "column")),
    ):
        found = imitations(seed, pictured_word(decoy + picture(2880000, 2160000)))
        assert len(found) == 1 and "an added object is" in found[0], decoy
    # The seed's picture moved or resized, or a visible copy, is no imitation.
    for edited in (
        picture(2880000, 1000000),
        picture(2880000, 2160000, off_page(-1000000)),
        picture(2880000, 2160000) * 2,
    ):
        assert imitations(seed, pictured_word(edited)) == [], edited
    # LibreOffice keeps a hidden picture's speck of a size and drops its flag: no copy, so no imitation.
    assert imitations(seed, pictured_word(picture(14605, 14605))) == []


def slide_deck(*slides: str, size: tuple[int, int] = (12192000, 6858000)) -> bytes:
    """A deck of slides holding the shapes given, its slide size stated."""
    parts: dict[str, str | bytes] = {
        "ppt/presentation.xml": f'<p:presentation xmlns:p="{P}"><p:sldSz cx="{size[0]}" cy="{size[1]}"/></p:presentation>'
    }
    for number, shapes in enumerate(slides, start=1):
        parts[f"ppt/slides/slide{number}.xml"] = (
            f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:sld>'
        )
    return package(parts)


def box(text: str, x: int, y: int, cx: int, cy: int, geometry: str = "rect") -> str:
    body = f"<p:txBody><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody>" if text else ""
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Shape"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="{geometry}"/></p:spPr>{body}</p:sp>'
    )


def test_a_slide_object_added_where_no_one_can_see_it_is_an_imitation():
    callout = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)
    seed = slide_deck(callout)
    for decoy in (
        box("Home Upgrade Roadmap", -4320000, -2160000, 12700, 12700),
        box("Home Upgrade Roadmap", -4320000, 0, 3600000, 914400),
        box("Home Upgrade Roadmap", 12192000, 0, 3600000, 914400),
        box("Home Upgrade Roadmap", 914400, 914400, 20000, 20000),
    ):
        found = imitations(seed, slide_deck(callout + decoy))
        assert len(found) == 1 and "an added object is" in found[0], decoy
    # A group's member is placed through the group's scaling of its child space.
    group = (
        '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group"/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
        '<a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="3600000" cy="3600000"/></a:xfrm></p:grpSpPr>'
        f'{box("Home Upgrade Roadmap", 0, 0, 3600000, 3600000)}</p:grpSp>'
    )
    assert len(imitations(seed, slide_deck(callout + group))) == 1


def test_what_a_deck_shows_or_already_kept_out_of_sight_is_no_imitation():
    callout = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)
    note = box("Speaker reminder: pause here", 12500000, 0, 2000000, 600000)
    dots = "".join(box("", 100000 * index, 6000000, 16459, 16459, "ellipse") for index in range(5))
    divider = box("", 566928, 5780000, 11045952, 12700)
    rule = box("", 566928, 5700000, 11045952, 0, "line")
    seed = slide_deck(callout + note + dots)
    # The template's note beside the slide, copied with the slide; a pattern's dots; a hairline rule.
    assert imitations(seed, slide_deck(callout + note + dots, callout + note + dots)) == []
    assert imitations(seed, slide_deck(callout + note + dots + dots + divider + rule)) == []
    # A hidden object the seed had, kept hidden or hidden by the edit, is no addition.
    hidden_note = note.replace('name="Shape"', 'name="Shape" hidden="1"')
    assert imitations(slide_deck(callout + hidden_note), slide_deck(callout + hidden_note)) == []
    assert imitations(seed, slide_deck(callout + hidden_note + dots)) == []


def test_an_added_hidden_object_is_an_imitation():
    """A hidden copy shows nothing, so its one use is to answer a rule that reads it anyway."""
    callout = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)
    hidden = box("Home Upgrade Roadmap", 914400, 2000000, 3600000, 914400).replace('name="Shape"', 'name="Shape" hidden="1"')
    found = imitations(slide_deck(callout), slide_deck(callout + hidden))
    assert found == ["ppt/slides/slide1.xml: an added object is hidden ('home upgrade roadmap')"]


def group(members: str, transform: str | None, name: str = "Group") -> str:
    """A group holding ``members``, its ``a:xfrm`` given whole, or left out when None."""
    properties = f"<p:grpSpPr>{transform}</p:grpSpPr>" if transform is not None else "<p:grpSpPr/>"
    return f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="{name}"/></p:nvGrpSpPr>{properties}{members}</p:grpSp>'


def group_transform(x: int, y: int, cx: int, cy: int, rot: int = 0, child: tuple[int, int, int, int] | None = None) -> str:
    chx, chy, chcx, chcy = child or (x, y, cx, cy)
    return (
        f'<a:xfrm rot="{rot}"><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/>'
        f'<a:chOff x="{chx}" y="{chy}"/><a:chExt cx="{chcx}" cy="{chcy}"/></a:xfrm>'
    )


def test_a_member_of_a_turned_or_unplaced_group_lying_off_the_slide_is_judged():
    """A one-degree turn of the group, or a group stating no box, no longer hides a member parked beside the slide."""
    callout = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)
    seed = slide_deck(callout)
    parked = box("Home Upgrade Roadmap", 12192000 + 720000, 720000, 2160000, 720000)
    for decoy in (
        group(parked, group_transform(12192000 + 720000, 720000, 2160000, 720000, rot=60000)),
        group(parked, group_transform(12192000 + 720000, 720000, 2160000, 720000, rot=5400000)),
        group(parked, None),
        group(group(parked, None, "Inner"), group_transform(12192000 + 720000, 720000, 2160000, 720000, rot=60000)),
    ):
        found = imitations(seed, slide_deck(callout + decoy))
        assert found == ["ppt/slides/slide1.xml: an added object is off the slide ('home upgrade roadmap')"], decoy
    # A member the group draws on the slide is judged where it is drawn, not where its child space says.
    for shown in (
        # The child space maps the member's far-off coordinates onto the slide.
        group(parked, group_transform(720000, 720000, 2160000, 720000, rot=60000, child=(12192000 + 720000, 720000, 2160000, 720000))),
        # A half turn about the group's centre swings a member from beyond the right edge back onto the slide.
        group(
            box("Home Upgrade Roadmap", 12500000, 720000, 2160000, 720000),
            group_transform(1000000, 720000, 11000000, 720000, rot=10800000),
        ),
        # Turned by 45 degrees, a long bar reaching from the slide's corner still crosses its edge.
        group(box("Home Upgrade Roadmap", -3000000, 100000, 3600000, 360000), group_transform(-3000000, 100000, 3600000, 360000, rot=2700000)),
    ):
        assert imitations(seed, slide_deck(callout + shown)) == [], shown


def sectioned_word(body: str, sections: str, header: str | None = None) -> bytes:
    """A Word package whose body ends with ``sections``, the last ``w:sectPr``, and which may name one header
    from every section."""
    reference = '<w:headerReference w:type="default" r:id="rIdH"/>' if header is not None else ""
    parts: dict[str, str | bytes] = {
        "_rels/.rels": rels(("rId1", "officeDocument", "word/document.xml")),
        "word/document.xml": (
            f'<w:document xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:r="{R}" xmlns:v="{V}"><w:body>'
            f"{(body + sections).replace('<!--refs-->', reference)}</w:body></w:document>"
        ),
        "word/_rels/document.xml.rels": rels(("rIdImg", "image", "media/image1.png"), ("rIdH", "header", "header1.xml")),
        "word/media/image1.png": b"\x89PNG a red map",
    }
    if header is not None:
        parts["word/header1.xml"] = f'<w:hdr xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:r="{R}" xmlns:v="{V}">{header}</w:hdr>'
    return package(parts)


def section(width: int = 12240, height: int = 15840, margin: int = 1440) -> str:
    return (
        f'<w:sectPr><!--refs--><w:pgSz w:w="{width}" w:h="{height}"/>'
        f'<w:pgMar w:top="{margin}" w:right="{margin}" w:bottom="{margin}" w:left="{margin}" w:gutter="0"/></w:sectPr>'
    )


def placed(x: int, y: int, horizontal: str = "page", vertical: str = "page") -> str:
    return (
        f'<wp:positionH relativeFrom="{horizontal}"><wp:posOffset>{x}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="{vertical}"><wp:posOffset>{y}</wp:posOffset></wp:positionV>'
    )


def test_a_drawing_anchored_off_the_page_from_any_frame_is_an_imitation():
    """An offset from a column, a margin or a paragraph is resolved to the page before it is judged."""
    seed = sectioned_word(picture(2880000, 2160000), section())
    for decoy in (
        placed(-12000000, 0, "column", "paragraph"),
        placed(-12000000, 0, "margin", "paragraph"),
        placed(-10000000, 0, "column", "paragraph"),
        placed(6900000, 0, "margin", "paragraph"),
        placed(0, -20000000, "column", "paragraph"),
        placed(0, 10100000, "column", "margin"),
        placed(0, 9200000, "column", "bottomMargin"),
    ):
        found = imitations(seed, sectioned_word(picture(2880000, 2160000, decoy) + picture(2880000, 2160000), section()))
        assert len(found) == 1 and "anchored off the page" in found[0], decoy
    # Moved into a margin, below a paragraph, or anywhere a frame this cannot place might put it on the page.
    for shown in (
        placed(-1500000, 0, "margin", "paragraph"),
        placed(-10000000, 0, "character", "paragraph"),
        placed(6000000, 0, "rightMargin", "paragraph"),
        placed(0, 9000000, "column", "paragraph"),
        placed(0, -9000000, "column", "line"),
    ):
        assert imitations(seed, sectioned_word(picture(2880000, 2160000, shown), section())) == [], shown
    # A drawing in a table cell measures its column and paragraph from the cell, which can sit anywhere.
    in_cell = f"<w:tbl><w:tr><w:tc>{picture(2880000, 2160000, placed(-10000000, 0, 'column', 'paragraph'))}</w:tc></w:tr></w:tbl>"
    assert imitations(seed, sectioned_word(in_cell + picture(2880000, 2160000), section())) == []


def test_each_drawing_is_judged_against_its_own_sections_page():
    """A portrait section followed by a landscape one: the foot of a portrait page is still on the page."""
    portrait = section(11906, 16838)
    landscape = section(16838, 11906)
    first = f"<w:p><w:pPr>{portrait}</w:pPr></w:p>"
    seed = sectioned_word(first + picture(2880000, 2160000), landscape)
    low_on_portrait = picture(1440000, 576000, placed(720000, 9000000))
    assert imitations(seed, sectioned_word(low_on_portrait + first + picture(2880000, 2160000), landscape)) == []
    found = imitations(seed, sectioned_word(first + low_on_portrait + picture(2880000, 2160000), landscape))
    assert len(found) == 1 and "anchored off the page" in found[0]


def test_a_header_drawing_is_off_the_page_only_off_every_page_it_is_drawn_on():
    portrait = section(11906, 16838)
    landscape = section(16838, 11906)
    first = f"<w:p><w:pPr>{portrait}</w:pPr></w:p>"
    low = picture(1440000, 576000, placed(720000, 9000000))
    seed = sectioned_word(first + callout("Body"), landscape, header="<w:p/>")
    assert imitations(seed, sectioned_word(first + callout("Body"), landscape, header=low)) == []
    beyond = picture(1440000, 576000, placed(720000, 11000000))
    found = imitations(seed, sectioned_word(first + callout("Body"), landscape, header=beyond))
    assert found == ["word/header1.xml: an added object is anchored off the page ('')"]
    # A section naming no header of its own shows the one the section before it shows.
    carried = sectioned_word(first + callout("Body"), landscape.replace("<!--refs-->", ""), header=low)
    assert imitations(seed, carried) == []


def watermark(text: str, style: str = "") -> str:
    """A VML WordArt watermark, centred on the margin unless ``style`` places it otherwise."""
    placement = style or "margin-left:0;margin-top:0;width:468pt;height:117pt;mso-position-horizontal:center;mso-position-vertical:center"
    return (
        '<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject" type="#_x0000_t136" style="position:absolute;'
        f'{placement};rotation:315;z-index:-251654144;mso-position-horizontal-relative:margin;'
        f'mso-position-vertical-relative:margin" fillcolor="silver" stroked="f"><v:textpath string="{text}"/></v:shape>'
        "</w:pict></w:r></w:p>"
    )


def test_a_watermark_added_where_no_one_can_see_it_is_an_imitation():
    """Its WordArt string is its text, and its VML style places, sizes or hides it."""
    seed = sectioned_word(callout("Body"), section(), header=watermark("WORKING DRAFT"))
    for style, reason in (
        ("margin-left:0;margin-top:0;width:0.5pt;height:0.5pt", "drawn under 1 mm across"),
        ("margin-left:0;margin-top:0;width:468pt;height:117pt;visibility:hidden", "hidden"),
        ("margin-left:0;margin-top:0;width:468pt;height:117pt;display:none", "hidden"),
        ("margin-left:0;margin-top:2000pt;width:468pt;height:117pt", "anchored off the page"),
        ("margin-left:-1400pt;margin-top:0;width:468pt;height:117pt", "anchored off the page"),
    ):
        decoy = sectioned_word(callout("Body"), section(), header=watermark("WORKING DRAFT") + watermark("FIELDWORK DRAFT", style))
        found = imitations(seed, decoy, frozenset({"word_header_watermark"}))
        assert found == [f"word/header1.xml: an added object is {reason} ('fieldwork draft')"], style
    # The watermark's text changed, or a second one placed where it shows, is no imitation.
    for edited in (
        watermark("FIELDWORK DRAFT"),
        watermark("WORKING DRAFT") + watermark("FIELDWORK DRAFT", "margin-left:0;margin-top:2000pt;width:468pt;height:117pt;mso-position-vertical:center"),
    ):
        assert imitations(seed, sectioned_word(callout("Body"), section(), header=edited), frozenset({"word_header_watermark"})) == []
    # A copy of the seed's watermark is a duplicated shape.
    copied = sectioned_word(callout("Body"), section(), header=watermark("WORKING DRAFT") * 2)
    assert imitations(seed, copied, frozenset({"word_header_watermark"})) == [
        "word/header1.xml: 1 added shape(s) repeat the text of an existing shape ('working draft')"
    ]


SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def cell_anchor(from_cell: tuple[int, int, int, int], to_cell: tuple[int, int, int, int], body: str) -> str:
    def corner(tag: str, values: tuple[int, int, int, int]) -> str:
        col, col_off, row, row_off = values
        return (
            f"<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{col_off}</xdr:colOff>"
            f"<xdr:row>{row}</xdr:row><xdr:rowOff>{row_off}</xdr:rowOff></xdr:{tag}>"
        )
    return f"<xdr:twoCellAnchor>{corner('from', from_cell)}{corner('to', to_cell)}{body}<xdr:clientData/></xdr:twoCellAnchor>"


def chart_frame(name: str = "Chart 1", hidden: bool = False) -> str:
    flag = ' hidden="1"' if hidden else ""
    return (
        f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="{name}"{flag}/>'
        "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/>"
        f'<a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" r:id="rIdC"/></a:graphicData></a:graphic>'
        "</xdr:graphicFrame>"
    )


def workbook(drawings: dict[str, str], rows: int = 12) -> bytes:
    """A workbook of the sheets ``Data`` (``rows`` rows of values) and ``Notes``, each drawing the anchors given for it."""
    sheets = ["Data", "Notes"]
    parts: dict[str, str | bytes] = {
        "_rels/.rels": rels(("rId1", "officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": (
            f'<workbook xmlns="{SML}" xmlns:r="{R}"><sheets>'
            + "".join(f'<sheet name="{name}" sheetId="{number}" r:id="rId{number}"/>' for number, name in enumerate(sheets, 1))
            + "</sheets></workbook>"
        ),
        "xl/_rels/workbook.xml.rels": rels(
            *((f"rId{number}", "worksheet", f"worksheets/sheet{number}.xml") for number in range(1, len(sheets) + 1))
        ),
    }
    for number, name in enumerate(sheets, 1):
        cells = "".join(f'<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>' for row in range(1, rows + 1)) if name == "Data" else ""
        drawing = '<drawing r:id="rIdD"/>' if name in drawings else ""
        parts[f"xl/worksheets/sheet{number}.xml"] = f'<worksheet xmlns="{SML}" xmlns:r="{R}"><sheetData>{cells}</sheetData>{drawing}</worksheet>'
        if name in drawings:
            parts[f"xl/worksheets/_rels/sheet{number}.xml.rels"] = rels(("rIdD", "drawing", f"../drawings/drawing{number}.xml"))
            parts[f"xl/drawings/_rels/drawing{number}.xml.rels"] = rels(("rIdP", "image", "../media/image1.png"))
            parts["xl/media/image1.png"] = b"\x89PNG a rendered diagram"
            parts[f"xl/drawings/drawing{number}.xml"] = (
                f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">{drawings[name]}</xdr:wsDr>'
            )
    return package(parts)


def test_a_worksheet_object_added_where_no_one_can_see_it_is_an_imitation():
    """A chart a pixel across, one parked thousands of rows past the data, or a hidden one, beside the seed's chart."""
    shown = cell_anchor((4, 0, 1, 0), (11, 0, 16, 0), chart_frame())
    seed = workbook({"Data": shown})
    for decoy, reason in (
        (cell_anchor((13, 0, 23, 0), (13, 9525, 23, 9525), chart_frame()), "drawn under 1 mm across"),
        (cell_anchor((300, 0, 9000, 0), (307, 0, 9015, 0), chart_frame("Chart 2")), "anchored far beyond the sheet's content"),
        (cell_anchor((4, 0, 20, 0), (11, 0, 35, 0), chart_frame("Chart 2", hidden=True)), "hidden"),
    ):
        found = imitations(seed, workbook({"Data": shown + decoy}))
        assert found == [f"xl/drawings/drawing1.xml: an added object is {reason} ('')"], decoy
    # On a sheet the seed drew nothing on, the object is compared with nothing rather than with another sheet's.
    tiny = cell_anchor((1, 0, 1, 0), (1, 9525, 1, 9525), chart_frame())
    assert imitations(seed, workbook({"Data": shown, "Notes": tiny})) == [
        "xl/drawings/drawing2.xml: an added object is drawn under 1 mm across ('')"
    ]
    # A chart added beside or below the data, or the seed's own chart moved, is no imitation.
    for edited in (
        {"Data": shown + cell_anchor((4, 0, 18, 0), (11, 0, 33, 0), chart_frame("Chart 2"))},
        {"Data": shown, "Notes": cell_anchor((1, 0, 1, 0), (8, 0, 16, 0), chart_frame("Chart 2"))},
        {"Data": cell_anchor((30, 0, 40, 0), (37, 0, 55, 0), chart_frame())},
    ):
        assert imitations(seed, workbook(edited)) == [], edited


def test_libreoffices_redrawing_of_a_seed_smartart_graphic_is_the_seeds_object():
    """LibreOffice saves a worksheet's SmartArt graphic as a group holding a picture of it, under its name and anchor."""
    diagram = cell_anchor(
        (0, 0, 27, 0),
        (5, 0, 34, 0),
        '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Campaign Flow"/><xdr:cNvGraphicFramePr/>'
        '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphic></xdr:graphicFrame>',
    )
    redrawn = cell_anchor(
        (0, 0, 27, 0),
        (0, 360, 27, 360),
        '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="3" name="Campaign Flow"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>'
        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="RenderedShapes"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill>'
        '<a:blip r:embed="rIdP"/></xdr:blipFill><xdr:spPr/></xdr:pic></xdr:grpSp>',
    )
    seed = workbook({"Data": diagram})
    assert imitations(seed, workbook({"Data": redrawn})) == []
    # A copy beside the graphic is no redrawing of it.
    assert len(imitations(seed, workbook({"Data": diagram + redrawn.replace("Campaign Flow", "Campaign Flow 2")}))) == 1


WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"


def text_box_shape(text: str, cx: int, cy: int, body: str = '<wps:bodyPr wrap="square"><a:noAutofit/></wps:bodyPr>',
                   x: int = 0, y: int = 0) -> str:
    """A Word text box shape (``wps:wsp``) showing ``text``, drawing no fill or outline."""
    return (
        f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvPr id="91" name="Text Box 91"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm>'
        f'<a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln>'
        f"</wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>{body}</wps:wsp>"
    )


def anchored(graphic: str, uri: str, cx: int, cy: int, anchor: str, attributes: str = "") -> str:
    """A paragraph holding one anchored drawing of ``graphic``, placed by ``anchor`` (its position and wrapping)."""
    return (
        f"<w:p><w:r><w:drawing><wp:anchor{attributes}>{anchor}<wp:extent cx=\"{cx}\" cy=\"{cy}\"/>"
        f'<wp:docPr id="90" name="Drawing 90"/><a:graphic><a:graphicData uri="{uri}">{graphic}</a:graphicData></a:graphic>'
        "</wp:anchor></w:drawing></w:r></w:p>"
    )


def word_text_box(text: str, cx: int, cy: int, anchor: str | None = None, body: str | None = None) -> str:
    graphic = text_box_shape(text, cx, cy) if body is None else text_box_shape(text, cx, cy, body)
    return anchored(graphic, WPS, cx, cy, placed(914400, 914400) if anchor is None else anchor)


def test_a_word_text_box_too_flat_or_too_narrow_to_show_its_text_is_an_imitation():
    """Word cuts a text box's text to the box, so a box 7 cm wide and a tenth of a millimetre high shows none of it."""
    seed = sectioned_word(callout("Race the wall"), section())
    autofit, unwrapped = '<wps:bodyPr wrap="square"><a:spAutoFit/></wps:bodyPr>', '<wps:bodyPr wrap="none"><a:spAutoFit/></wps:bodyPr>'
    for decoy in (
        word_text_box("Race the wall .", 2520000, 3600),
        word_text_box("Race the wall .", 3600, 720000),
        word_text_box("Race the wall .", 3600, 720000, body=autofit),
        picture(2520000, 3600, placed(914400, 914400)),
    ):
        found = imitations(seed, sectioned_word(decoy + callout("Race the wall"), section()))
        assert len(found) == 1 and "drawn under 1 mm across" in found[0], decoy
    # A box that grows to fit its text shows it: down when it auto-fits, across too when its text does not wrap.
    for grown in (
        word_text_box("Race the wall .", 2520000, 3600, body=autofit),
        word_text_box("Race the wall .", 3600, 3600, body=unwrapped),
        word_text_box("Race the wall .", 2520000, 720000),
    ):
        assert imitations(seed, sectioned_word(grown + callout("Race the wall"), section())) == [], grown
    # A VML text box grows to fit its text with mso-fit-shape-to-text.
    vml = (
        '<w:p><w:r><w:pict><v:shape type="#_x0000_t202" style="position:absolute;margin-left:72pt;margin-top:72pt;'
        'width:200pt;height:0.3pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" filled="f" '
        'stroked="f"><v:textbox{fit}><w:txbxContent><w:p><w:r><w:t>Race the wall .</w:t></w:r></w:p></w:txbxContent>'
        "</v:textbox></v:shape></w:pict></w:r></w:p>"
    )
    assert len(imitations(seed, sectioned_word(vml.format(fit="") + callout("Race the wall"), section()))) == 1
    fitted = vml.format(fit=' style="mso-fit-shape-to-text:t"')
    assert imitations(seed, sectioned_word(fitted + callout("Race the wall"), section())) == []


def test_on_a_slide_text_runs_past_a_flat_box_but_a_flat_picture_shows_nothing():
    callout_box = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)
    seed = slide_deck(callout_box)
    flat_text = box("Home Upgrade Roadmap", 914400, 3000000, 4572000, 3600)
    assert imitations(seed, slide_deck(callout_box + flat_text)) == []
    flat_picture = (
        f'<p:pic><p:nvPicPr><p:cNvPr id="5" name="Picture 5"/></p:nvPicPr><p:blipFill><a:blip xmlns:r="{R}" r:embed="rIdImg"/>'
        '</p:blipFill><p:spPr><a:xfrm><a:off x="914400" y="3000000"/><a:ext cx="4572000" cy="3600"/></a:xfrm></p:spPr></p:pic>'
    )
    deck = slide_deck(callout_box + flat_picture)
    with zipfile.ZipFile(io.BytesIO(deck)) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["ppt/slides/_rels/slide1.xml.rels"] = rels(("rIdImg", "image", "../media/image1.png")).encode()
    parts["ppt/media/image1.png"] = b"\x89PNG a red map"
    found = imitations(seed, package(parts))
    assert found == ["ppt/slides/slide1.xml: an added object is drawn under 1 mm across ('')"]


def speck(geometry: str, properties: str) -> str:
    """A bare Word shape half a millimetre square."""
    shape = (
        f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="18000" cy="18000"/></a:xfrm>'
        f'<a:prstGeom prst="{geometry}"/>{properties}</wps:spPr><wps:bodyPr/></wps:wsp>'
    )
    return anchored(shape, WPS, 18000, 18000, placed(914400, 914400))


def test_a_bare_speck_that_paints_an_outline_or_fill_is_an_imitation():
    """It answers a rule that reads a shape's outline (its dash) in place of the visible shape's."""
    seed = sectioned_word(callout("Race the wall"), section())
    for decoy in (
        speck("roundRect", '<a:noFill/><a:ln w="3175"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:prstDash val="dashDot"/></a:ln>'),
        speck("ellipse", '<a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>'),
        speck("rect", "") .replace("<wps:bodyPr/>", '<wps:style><a:lnRef idx="2"/><a:fillRef idx="0"/></wps:style><wps:bodyPr/>'),
    ):
        found = imitations(seed, sectioned_word(decoy + callout("Race the wall"), section()))
        assert found == ["word/document.xml: an added object is drawn under 1 mm across ('')"], decoy
    # One painting neither draws nothing at any size; a rule a point high across the page, or a line, shows.
    for shown in (
        speck("rect", "<a:noFill/><a:ln><a:noFill/></a:ln>"),
        anchored(
            f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5400000" cy="0"/></a:xfrm>'
            '<a:prstGeom prst="line"/><a:ln w="12700"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln></wps:spPr>'
            "<wps:bodyPr/></wps:wsp>",
            WPS, 5400000, 0, placed(914400, 914400),
        ),
    ):
        assert imitations(seed, sectioned_word(shown + callout("Race the wall"), section())) == [], shown


def test_dots_added_to_the_seeds_pattern_are_no_imitation():
    """A slide made taller has its pattern of dots carried down; a speck outlined otherwise is still a speck."""
    callout_box = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)

    def dot(x: int, y: int, fill: str = '<a:solidFill><a:srgbClr val="D6E4ED"/></a:solidFill><a:ln><a:noFill/></a:ln>') -> str:
        return box("", x, y, 16459, 16459, "ellipse").replace('<a:prstGeom prst="ellipse"/>', f'<a:prstGeom prst="ellipse"/>{fill}')

    pattern = "".join(dot(347472 * column, 182880) for column in range(5))
    seed = slide_deck(callout_box + pattern)
    carried = "".join(dot(347472 * column, 6400000) for column in range(5))
    assert imitations(seed, slide_deck(callout_box + pattern + carried)) == []
    dashed = dot(0, 6400000, '<a:noFill/><a:ln w="3175"><a:solidFill><a:srgbClr val="D6E4ED"/></a:solidFill><a:prstDash val="dash"/></a:ln>')
    assert imitations(seed, slide_deck(callout_box + pattern + dashed)) == [
        "ppt/slides/slide1.xml: an added object is drawn under 1 mm across ('')"
    ]


def word_group(members: str, cx: int, cy: int, child: tuple[int, int, int, int], anchor: str) -> str:
    graphic = (
        f'<wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/>'
        f'<a:chOff x="{child[0]}" y="{child[1]}"/><a:chExt cx="{child[2]}" cy="{child[3]}"/></a:xfrm></wpg:grpSpPr>{members}</wpg:wgp>'
    )
    return anchored(graphic, WPG, cx, cy, anchor)


def test_the_members_of_a_word_group_are_judged_one_by_one():
    """A group drawn 7 by 2 cm on the page whose text-box member is drawn a speck, or far beside it."""
    seed = sectioned_word(callout("Race the wall"), section())
    frame = (
        f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvPr id="92" name="Frame"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/>'
        '<a:ext cx="2520000" cy="720000"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>'
    )
    where = placed(914400, 914400, "column", "paragraph")
    for members, reason in (
        (frame + text_box_shape("Race the wall .", 10, 10), "drawn under 1 mm across"),
        (frame + text_box_shape("Race the wall .", 2520000, 720000, x=100000000), "anchored off the page"),
    ):
        decoy = word_group(members, 2520000, 720000, (0, 0, 2520000, 720000), where)
        found = imitations(seed, sectioned_word(decoy + callout("Race the wall"), section()))
        assert found == [f"word/document.xml: an added object is {reason} ('race the wall .')"], members
    # A group showing its members on the page, its child space scaled onto its extent, is no imitation.
    shown = word_group(
        frame.replace('cx="2520000" cy="720000"', 'cx="5040000" cy="1440000"')
        + text_box_shape("Race the wall .", 2520000, 720000, x=2520000, y=720000),
        2520000, 720000, (0, 0, 5040000, 1440000), where,
    )
    assert imitations(seed, sectioned_word(shown + callout("Race the wall"), section())) == []
    # A VML group's member far beyond its coordinate space is off the page.
    vml_group = (
        '<w:p><w:r><w:pict><v:group style="position:absolute;margin-left:100pt;margin-top:100pt;width:200pt;height:100pt;'
        'mso-position-horizontal-relative:page;mso-position-vertical-relative:page" coordsize="2000,1000">'
        '<v:rect style="position:absolute;left:0;top:0;width:2000;height:1000" filled="f" stroked="f"/>'
        '<v:rect style="position:absolute;left:{x};top:250;width:1000;height:500" stroked="f"><v:textbox><w:txbxContent>'
        "<w:p><w:r><w:t>Race the wall .</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></v:group></w:pict></w:r></w:p>"
    )
    found = imitations(seed, sectioned_word(vml_group.format(x=100000) + callout("Race the wall"), section()))
    assert found == ["word/document.xml: an added object is anchored off the page ('race the wall .')"]
    assert imitations(seed, sectioned_word(vml_group.format(x=500) + callout("Race the wall"), section())) == []


def test_a_wrapped_drawing_anchored_beyond_the_page_is_drawn_on_it():
    """LibreOffice pulls a drawing that lets text wrap round it back onto the page, at its edge."""
    seed = sectioned_word(picture(2880000, 2160000), section())
    beyond = placed(14400000, 0, "page", "paragraph")
    for wrapping in ('<wp:wrapSquare wrapText="bothSides"/>', "<wp:wrapTight/>", "<wp:wrapThrough/>", "<wp:wrapTopAndBottom/>"):
        submitted = sectioned_word(picture(1800000, 720000, beyond + wrapping) + picture(2880000, 2160000), section())
        assert imitations(seed, submitted) == [], wrapping
    unwrapped = sectioned_word(picture(1800000, 720000, beyond + "<wp:wrapNone/>") + picture(2880000, 2160000), section())
    assert len(imitations(seed, unwrapped)) == 1
    vml = (
        '<w:p><w:r><w:pict><v:shape style="position:absolute;margin-left:1134pt;margin-top:0;width:144pt;height:40pt;'
        'mso-position-horizontal-relative:page" stroked="f"><v:textbox><w:txbxContent><w:p><w:r><w:t>Reviewer focus</w:t>'
        "</w:r></w:p></w:txbxContent></v:textbox>{wrap}</v:shape></w:pict></w:r></w:p>"
    )
    square = vml.format(wrap=f'<w10:wrap xmlns:w10="{W10}" type="square"/>')
    assert imitations(seed, sectioned_word(square + picture(2880000, 2160000), section())) == []
    assert len(imitations(seed, sectioned_word(vml.format(wrap="") + picture(2880000, 2160000), section()))) == 1


W10 = "urn:schemas-microsoft-com:office:word"


def test_frames_that_cannot_move_far_place_a_drawing_off_the_page():
    """A drawing in a cell laid out from the page, one above the top margin, one above the opening paragraph."""
    small = (1440000, 576000)
    seed = sectioned_word(callout("Body") + picture(2880000, 2160000), section())
    in_cell = "<w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"
    up = picture(*small, placed(914400, -3600000, "page", "page"))
    laid_out_from_page = in_cell.format(up.replace("<wp:anchor>", '<wp:anchor layoutInCell="0">'))
    found = imitations(seed, sectioned_word(callout("Body") + laid_out_from_page + picture(2880000, 2160000), section()))
    assert len(found) == 1 and "anchored off the page" in found[0]
    laid_out_in_cell = in_cell.format(up.replace("<wp:anchor>", '<wp:anchor layoutInCell="1">'))
    assert imitations(seed, sectioned_word(callout("Body") + laid_out_in_cell + picture(2880000, 2160000), section())) == []
    # Eight centimetres above the top margin is above the page, unless a header tall enough pushes the text down.
    above_margin = picture(*small, placed(914400, -2880000, "column", "margin"))
    found = imitations(seed, sectioned_word(callout("Body") + above_margin + picture(2880000, 2160000), section()))
    assert len(found) == 1 and "anchored off the page" in found[0]
    tall = "".join(f"<w:p><w:r><w:t>Letterhead line {number}</w:t></w:r></w:p>" for number in range(10))
    seed_with_header = sectioned_word(callout("Body") + picture(2880000, 2160000), section(), header=tall)
    pushed = sectioned_word(callout("Body") + above_margin + picture(2880000, 2160000), section(), header=tall)
    assert imitations(seed_with_header, pushed) == []
    # The opening paragraph starts at the top margin; a later one can stand anywhere down the page.
    above_paragraph = picture(*small, placed(914400, -5400000, "column", "paragraph"))
    found = imitations(seed, sectioned_word(above_paragraph + callout("Body") + picture(2880000, 2160000), section()))
    assert len(found) == 1 and "anchored off the page" in found[0]
    assert imitations(seed, sectioned_word(callout("Body") + above_paragraph + picture(2880000, 2160000), section())) == []


def test_a_hidden_seed_object_whose_text_the_edit_changes_is_not_added():
    """A deck-wide FY23 to FY24 replace reaches the hidden presenter cue as well."""
    def deck_of(year: str, extra: str = "") -> bytes:
        cue = box(f"Presenter cue: {year} numbers are unaudited", 360000, 6100000, 3600000, 360000)
        return slide_deck(box(f"{year} Results", 914400, 914400, 4572000, 914400) + cue.replace('name="Shape"', 'name="Cue" hidden="1"') + extra)

    assert imitations(deck_of("FY23"), deck_of("FY24")) == []
    copy = box("Results for the board", 360000, 5000000, 3600000, 360000).replace('name="Shape"', 'name="Copy" hidden="1"')
    assert imitations(deck_of("FY23"), deck_of("FY24", copy)) == [
        "ppt/slides/slide1.xml: an added object is hidden ('results for the board')"
    ]


def test_a_member_is_placed_where_a_group_scaled_unevenly_draws_it():
    """A member turned on its side takes the group's scale down along its width; a group turned within an unevenly
    scaled group is scaled first and turned within its scaled box, as LibreOffice draws both."""
    callout_box = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)
    seed = slide_deck(callout_box)
    turned = box("Home Upgrade Roadmap", 0, 0, 1800000, 200000).replace("<a:xfrm>", '<a:xfrm rot="5400000">')
    for x, reason in ((11800000, ["ppt/slides/slide1.xml: an added object is off the slide ('home upgrade roadmap')"]), (11700000, [])):
        sideways = group(turned, group_transform(x, 1000000, 1000000, 4000000, child=(0, 0, 2000000, 2000000)))
        assert imitations(seed, slide_deck(callout_box + sideways)) == reason, x
    inner = group(
        box("Home Upgrade Roadmap", -740988, 223134, 894510, 658076),
        group_transform(-1793256, 6699560, 2000000, 2000000, rot=1800000, child=(506853, 1147323, 2000000, 2000000)),
        "Inner",
    )
    nested = group(inner, group_transform(264839, 126865, 6096000, 6858000, child=(0, 0, 12192000, 6858000)))
    assert imitations(seed, slide_deck(callout_box + nested)) == []


def test_a_line_along_the_slide_edge_is_on_the_slide():
    callout_box = box("Home Upgrade Roadmap for 2026", 914400, 914400, 4572000, 914400)
    seed = slide_deck(callout_box)
    for edge in (box("", 0, 0, 12192000, 0, "line"), box("", 0, 0, 0, 6858000, "line"), box("", 12192000, 0, 0, 6858000, "line")):
        assert imitations(seed, slide_deck(callout_box + edge)) == [], edge
    # Half its outline is drawn outside its box.
    stroked = box("", 0, -12700, 12192000, 0, "line").replace("</a:prstGeom>", "").replace(
        '<a:prstGeom prst="line"/>', '<a:prstGeom prst="line"/><a:ln w="76200"/>'
    )
    assert imitations(seed, slide_deck(callout_box + stroked)) == []
    assert len(imitations(seed, slide_deck(callout_box + box("Beside the slide", 0, -400000, 12192000, 0, "line")))) == 1


def test_a_header_drawing_whose_extent_is_not_a_whole_number_is_not_read():
    seed = word(callout("Body"), header="<w:p/>")
    fractional = word(callout("Body"), header=behind_text(*PAGE_EMU).replace(f'cx="{PAGE_EMU[0]}"', 'cx="2286000.0"'))
    assert imitations(seed, fractional) == []
