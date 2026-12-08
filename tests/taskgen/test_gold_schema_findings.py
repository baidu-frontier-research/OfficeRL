"""The gold gate's schema findings: what an edit introduced, and nothing for an unreadable file."""

from __future__ import annotations

import zipfile
from pathlib import Path

from taskgen.core.workflow.build_checks import schema_findings

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PARAGRAPH = "<w:p><w:pPr>{}</w:pPr><w:r><w:t>Text</w:t></w:r></w:p>"


def write(path: Path, body: str) -> Path:
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>')
    return path


def test_an_edit_that_breaks_the_schema_gets_one_finding_per_part(tmp_path):
    seed = write(tmp_path / "seed.docx", PARAGRAPH.format("<w:keepNext/>"))
    fine = write(tmp_path / "fine.docx", PARAGRAPH.format('<w:keepNext/><w:spacing w:before="120"/>'))
    broken = write(tmp_path / "broken.docx", PARAGRAPH.format('<w:spacing w:before="120"/><w:keepNext/>'))
    assert schema_findings(seed, fine) == []
    findings = schema_findings(seed, broken)
    assert [finding["check_id"] for finding in findings] == ["schema"]
    assert "word/document.xml" in findings[0]["problem"] and "keepNext" in findings[0]["evidence"]


def test_an_unreadable_gold_is_left_to_the_artifact_validation(tmp_path):
    seed = write(tmp_path / "seed.docx", PARAGRAPH.format(""))
    torn = tmp_path / "torn.docx"
    torn.write_bytes(b"not a zip")
    assert schema_findings(seed, torn) == []
