"""What a document shows where its markup offers more than one thing to show.

An ``mc:AlternateContent`` offers its content twice, and an application shows the first
``mc:Choice`` whose namespaces it implements, else the ``mc:Fallback``: a choice requiring a
namespace no application implements is passed over, however its prefix is spelled. An image is
what it draws, not its bytes.
"""

from __future__ import annotations

import io
import unittest
import zipfile

from lxml import etree
from PIL import Image

from officerl_rules.engine import evaluate_rule
from officerl_rules.models import RuleDefinition
from officerl_rules.ooxml import (
    OpenXmlPackage,
    UnreadableDocument,
    image_digest,
    images_alike,
    local_name,
    mce_required_namespaces,
    mce_shown_iter,
    mce_taken_branch,
)

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
MADE_UP_NS = "http://schemas.microsoft.com/office/powerpoint/2099/main"


def package(parts: dict[str, str]) -> OpenXmlPackage:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        for name, xml in parts.items():
            archive.writestr(name, xml)
    return OpenXmlPackage(buffer.getvalue())


def alternate(prefix: str, namespace: str | None, *, declared_on_root: bool = False) -> str:
    declaration = f' xmlns:{prefix}="{namespace}"' if namespace is not None else ""
    root_declaration, choice_declaration = (declaration, "") if declared_on_root else ("", declaration)
    return (
        f'<root xmlns:mc="{MC_NS}"{root_declaration}><mc:AlternateContent>'
        f'<mc:Choice{choice_declaration} Requires="{prefix}"><chosen/></mc:Choice>'
        "<mc:Fallback><fallback/></mc:Fallback></mc:AlternateContent></root>"
    )


def taken(xml: str, application: str) -> str:
    root = package({"part.xml": xml}).xml("part.xml")
    branch = mce_taken_branch(root[0], application)
    return "" if branch is None else local_name(branch[0].tag)


class TakenBranchTests(unittest.TestCase):
    def test_a_choice_is_taken_only_for_namespaces_office_implements(self) -> None:
        self.assertEqual(taken(alternate("p14", P14_NS), "powerpoint"), "chosen")
        self.assertEqual(taken(alternate("p14", P14_NS, declared_on_root=True), "powerpoint"), "chosen")
        self.assertEqual(taken(alternate("p99", MADE_UP_NS), "powerpoint"), "fallback")
        # A known prefix bound to a namespace of one's own names that namespace.
        self.assertEqual(taken(alternate("p14", MADE_UP_NS), "powerpoint"), "fallback")
        self.assertEqual(taken(alternate("a14", "urn:example:not-implemented"), "excel"), "fallback")

    def test_an_undeclared_prefix_reads_by_convention(self) -> None:
        self.assertEqual(taken(alternate("a14", None), "excel"), "chosen")
        self.assertEqual(taken(alternate("bogus", None), "word"), "fallback")
        root = package({"part.xml": alternate("p14", P14_NS)}).xml("part.xml")
        self.assertEqual(mce_required_namespaces(root[0][0]), [P14_NS])

    def test_a_branch_libreoffice_alone_takes_leaves_the_document_unreadable(self) -> None:
        # LibreOffice reads wps by its name in a Word document, whatever it is bound to.
        with self.assertRaises(UnreadableDocument):
            taken(alternate("wps", "urn:example:not-implemented"), "word")
        self.assertEqual(taken(alternate("wps", WPS_NS), "word"), "chosen")
        # A choice Office takes and LibreOffice passes over shows what its fallback shows.
        self.assertEqual(taken(alternate("w15", "http://schemas.microsoft.com/office/word/2012/wordml"), "word"), "chosen")

    def test_an_element_parsed_by_lxml_knows_its_bindings(self) -> None:
        root = etree.fromstring(alternate("p99", MADE_UP_NS).encode())
        self.assertEqual(local_name(mce_taken_branch(root[0], "powerpoint")[0].tag), "fallback")

    def test_the_shown_walk_leaves_out_the_branch_passed_over(self) -> None:
        root = package({"part.xml": alternate("p99", MADE_UP_NS)}).xml("part.xml")
        names = [local_name(element.tag) for element in mce_shown_iter(root, "powerpoint")]
        self.assertIn("fallback", names)
        self.assertNotIn("chosen", names)


class ShownBranchRuleTests(unittest.TestCase):
    """A rule reads the branch the document shows, not one no application draws."""

    def word(self, choice_namespace: str) -> OpenXmlPackage:
        w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        body = (
            f'<w:document xmlns:w="{w}" xmlns:mc="{MC_NS}" xmlns:w16du="{choice_namespace}"><w:body>'
            '<w:p><mc:AlternateContent><mc:Choice Requires="w16du"><w:r><w:t>Status: Final</w:t></w:r></mc:Choice>'
            "<mc:Fallback><w:r><w:t>Status: Draft</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>"
            "</w:body></w:document>"
        )
        rels = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/></Relationships>'
        )
        return package({"_rels/.rels": rels, "word/document.xml": body})

    def test_a_choice_requiring_a_made_up_namespace_says_nothing(self) -> None:
        def present(doc: OpenXmlPackage, text: str) -> bool:
            rule = RuleDefinition("word_document_text_presence", {"text": text, "expected_present": True}, id="t", error_message="t")
            return evaluate_rule("Word", doc, rule, None).passed

        made_up = self.word("urn:example:not-implemented:2099")
        self.assertTrue(present(made_up, "Status: Draft"))
        self.assertFalse(present(made_up, "Status: Final"))
        real = self.word("http://schemas.microsoft.com/office/word/2023/wordml/word16du")
        self.assertTrue(present(real, "Status: Final"))


class ImageDigestTests(unittest.TestCase):
    def test_an_image_is_told_by_its_pixels(self) -> None:
        buffer = io.BytesIO()
        Image.new("RGB", (4, 4), "red").save(buffer, "PNG")
        png = buffer.getvalue()
        self.assertEqual(image_digest(png), image_digest(png + b"\0" * 16))
        again = io.BytesIO()
        Image.new("RGB", (4, 4), "red").save(again, "BMP")
        self.assertEqual(image_digest(png), image_digest(again.getvalue()))
        other = io.BytesIO()
        Image.new("RGB", (4, 4), "blue").save(other, "PNG")
        self.assertNotEqual(image_digest(png), image_digest(other.getvalue()))
        self.assertNotEqual(image_digest(b"not an image"), image_digest(png))

    def test_a_pixel_edited_leaves_the_image_looking_alike(self) -> None:
        def encoded(image: Image.Image, kind: str) -> bytes:
            buffer = io.BytesIO()
            image.save(buffer, kind)
            return buffer.getvalue()

        logo = Image.new("RGB", (200, 120), "white")
        logo.paste((0, 0, 128), (150, 20, 190, 100))
        edited = logo.copy()
        edited.putpixel((5, 5), (0, 255, 0))
        other = Image.new("RGB", (200, 120), "white")
        other.paste((0, 0, 128), (10, 20, 50, 100))
        original = image_digest(encoded(logo, "PNG"))
        self.assertNotEqual(original, image_digest(encoded(edited, "PNG")))
        self.assertTrue(images_alike(original, image_digest(encoded(edited, "PNG"))))
        self.assertTrue(images_alike(original, image_digest(encoded(logo, "JPEG"))))
        self.assertFalse(images_alike(original, image_digest(encoded(other, "PNG"))))
        self.assertFalse(images_alike(original, None))


if __name__ == "__main__":
    unittest.main()
