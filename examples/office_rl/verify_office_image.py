#!/usr/bin/env python3
"""Fail fast unless the ReAct Office image can create, render, and inspect files, and drive
LibreOffice over UNO from the system python3."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from lxml import etree
from openpyxl import Workbook, load_workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from pypdf import PdfReader
from xlsxwriter import Workbook as XlsxWriterWorkbook


def _run(*argv: str, timeout: float = 120.0) -> None:
    subprocess.run(argv, check=True, timeout=timeout)


def _require_commands() -> None:
    commands = (
        "bash",
        "fc-match",
        "file",
        "find",
        "grep",
        "jq",
        "libreoffice",
        "pdftoppm",
        "pdfinfo",
        "qpdf",
        "rg",
        "tesseract",
        "tmux",
        "unzip",
        "xmllint",
        "zip",
    )
    missing = [command for command in commands if shutil.which(command) is None]
    if missing:
        raise RuntimeError(f"missing required Office image commands: {missing}")


def _verify_fonts() -> None:
    for family in ("Noto Sans CJK SC", "Carlito", "Caladea"):
        result = subprocess.run(
            ("fc-match", "-f", "%{family}\n", family),
            check=True,
            capture_output=True,
            text=True,
            timeout=10,
        )
        if family.casefold() not in result.stdout.casefold():
            raise RuntimeError(f"required font family is unavailable: {family}")


def _create_documents(root: Path) -> list[Path]:
    smoke_text = "Office smoke check 办公文档"
    xlsx = root / "smoke-sheet.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = smoke_text
    workbook.save(xlsx)
    assert load_workbook(xlsx).active["A1"].value == smoke_text

    xlsxwriter_file = root / "smoke-xlsxwriter.xlsx"
    xlsxwriter = XlsxWriterWorkbook(xlsxwriter_file)
    xlsxwriter.add_worksheet("Sheet1").write("A1", smoke_text)
    xlsxwriter.close()

    docx = root / "smoke-document.docx"
    document = Document()
    document.add_paragraph(smoke_text)
    document.save(docx)
    assert Document(docx).paragraphs[0].text == smoke_text

    pptx = root / "smoke-presentation.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text = smoke_text
    presentation.save(pptx)
    assert len(Presentation(pptx).slides) == 1

    etree.fromstring(b"<office-smoke-check/>")
    return [xlsx, xlsxwriter_file, docx, pptx]


def _verify_rendering(documents: list[Path], root: Path) -> None:
    render_dir = root / "rendered"
    profile_dir = root / "libreoffice-profile"
    render_dir.mkdir()
    profile_dir.mkdir()

    for document in documents:
        _run(
            "libreoffice",
            f"-env:UserInstallation={profile_dir.as_uri()}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(render_dir),
            str(document),
        )
        _run("unzip", "-t", str(document))

    pdfs = sorted(render_dir.glob("*.pdf"))
    if len(pdfs) != len(documents):
        raise RuntimeError(f"expected {len(documents)} rendered PDFs, found {len(pdfs)}")
    for pdf in pdfs:
        if not pdf.is_file() or pdf.stat().st_size == 0:
            raise RuntimeError(f"LibreOffice produced no usable PDF for {pdf.stem}")
        _run("qpdf", "--check", str(pdf))
        _run("pdfinfo", str(pdf))
        if not PdfReader(pdf).pages:
            raise RuntimeError(f"rendered PDF has no pages: {pdf}")

    preview_prefix = root / "preview"
    _run("pdftoppm", "-f", "1", "-singlefile", "-png", str(pdfs[0]), str(preview_prefix))
    preview = preview_prefix.with_suffix(".png")
    with Image.open(preview) as image:
        image.verify()
    _run("tesseract", str(preview), "stdout", "-l", "eng")


def _verify_uno(documents: list[Path], root: Path) -> None:
    """The system python3 drives a headless LibreOffice over UNO: connects, opens, saves."""
    import time

    import uno
    from com.sun.star.beans import PropertyValue

    profile_dir = root / "uno-profile"
    pipe = f"uni_agent_verify_{time.monotonic_ns()}"
    office = subprocess.Popen(
        (
            "soffice",
            f"-env:UserInstallation={profile_dir.as_uri()}",
            "--headless",
            "--invisible",
            "--norestore",
            f"--accept=pipe,name={pipe};urp;",
        ),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        deadline = time.monotonic() + 60
        while True:
            try:
                remote = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
                break
            except Exception:
                if time.monotonic() > deadline:
                    raise
                time.sleep(0.5)
        desktop = remote.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", remote)
        hidden = PropertyValue(Name="Hidden", Value=True)
        source = next(document for document in documents if document.suffix == ".xlsx")
        target = root / "uno-saved.xlsx"
        doc = desktop.loadComponentFromURL(source.as_uri(), "_blank", 0, (hidden,))
        doc.Sheets.insertNewByName("UnoCheck", 0)
        doc.storeToURL(target.as_uri(), (PropertyValue(Name="FilterName", Value="Calc MS Excel 2007 XML"),))
        doc.close(True)
        if "UnoCheck" not in load_workbook(target).sheetnames:
            raise RuntimeError("a workbook saved through UNO lost the sheet UNO added")
    finally:
        office.terminate()
        office.wait(timeout=30)


def main() -> None:
    _require_commands()
    _verify_fonts()
    with tempfile.TemporaryDirectory(prefix="uni-agent-office-image-") as tmp:
        root = Path(tmp)
        documents = _create_documents(root)
        _verify_rendering(documents, root)
        _verify_uno(documents, root)
    print("Office image verification passed.", flush=True)


if __name__ == "__main__":
    main()
