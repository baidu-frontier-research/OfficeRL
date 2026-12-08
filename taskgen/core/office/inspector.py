"""A structural summary of an Office file, for the audit, and the minimum an initial document must hold to be worth building on."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any


def inspect_office_file(path: Path, app: str) -> dict[str, Any]:
    return {"Excel": inspect_excel, "Word": inspect_word, "PPT": inspect_ppt}[app](path)


def inspect_excel(path: Path) -> dict[str, Any]:
    from openpyxl import load_workbook

    workbook = load_workbook(path, data_only=False)
    sheets, total_formulas = [], 0
    for worksheet in workbook.worksheets:
        populated = [cell for cell in worksheet._cells.values() if cell.value is not None]
        formulas = [
            {"cell": cell.coordinate, "formula": cell.value}
            for cell in populated
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
        total_formulas += len(formulas)
        sheets.append(
            {
                "name": worksheet.title,
                "state": worksheet.sheet_state,
                "max_row": worksheet.max_row,
                "max_column": worksheet.max_column,
                "non_empty_cells": len(populated),
                "styled_cells": sum(1 for cell in worksheet._cells.values() if cell.has_style),
                "value_samples": [{"cell": cell.coordinate, "value": str(cell.value)[:200]} for cell in populated[:80]],
                "formula_samples": formulas[:40],
                "merged_ranges": [str(item) for item in worksheet.merged_cells.ranges][:40],
                "tables": sorted(worksheet.tables.keys()),
                "chart_count": len(worksheet._charts),
                "image_count": len(worksheet._images),
                "data_validation_count": len(worksheet.data_validations.dataValidation),
                "freeze_panes": str(worksheet.freeze_panes or ""),
                "auto_filter": str(worksheet.auto_filter.ref or ""),
            }
        )

    return {
        "app": "Excel",
        "file_format": "xlsx",
        "file_name": path.name,
        "sheet_count": len(sheets),
        "sheets": sheets,
        "defined_names": sorted(str(item) for item in workbook.defined_names),
        "total_non_empty_cells": sum(sheet["non_empty_cells"] for sheet in sheets),
        "total_formula_cells": total_formulas,
        "total_styled_cells": sum(sheet["styled_cells"] for sheet in sheets),
    }


def inspect_word(path: Path) -> dict[str, Any]:
    from docx import Document

    document = Document(path)
    paragraphs = [paragraph for paragraph in document.paragraphs if paragraph.text.strip()]
    headings = [
        paragraph.text.strip()
        for paragraph in paragraphs
        if paragraph.style and paragraph.style.name.startswith("Heading")
    ]

    tables = [
        {
            "index": index,
            "rows": len(table.rows),
            "columns": len(table.columns),
            "style": table.style.name if table.style else "",
            "cell_samples": [
                {"row": row_index, "column": column_index, "text": cell.text.strip()[:200]}
                for row_index, row in enumerate(table.rows[:6], start=1)
                for column_index, cell in enumerate(row.cells[:8], start=1)
                if cell.text.strip()
            ],
        }
        for index, table in enumerate(document.tables, start=1)
    ]

    sections = [
        {
            "index": index,
            "page_width": int(section.page_width or 0),
            "page_height": int(section.page_height or 0),
            "top_margin": int(section.top_margin or 0),
            "bottom_margin": int(section.bottom_margin or 0),
            "header_text": [item.text.strip() for item in section.header.paragraphs if item.text.strip()][:10],
            "footer_text": [item.text.strip() for item in section.footer.paragraphs if item.text.strip()][:10],
        }
        for index, section in enumerate(document.sections, start=1)
    ]

    return {
        "app": "Word",
        "file_format": "docx",
        "file_name": path.name,
        "paragraph_count": len(paragraphs),
        "text_character_count": sum(len(item.text) for item in paragraphs),
        "paragraph_samples": [item.text.strip()[:300] for item in paragraphs[:40]],
        "heading_count": len(headings),
        "headings": headings[:30],
        "numbered_or_bulleted_paragraphs": sum(
            1 for paragraph in paragraphs if paragraph._p.pPr is not None and paragraph._p.pPr.numPr is not None
        ),
        "paragraph_styles": dict(
            Counter(paragraph.style.name if paragraph.style else "" for paragraph in paragraphs).most_common(20)
        ),
        "table_count": len(tables),
        "tables": tables[:20],
        "image_count": len(document.inline_shapes),
        "section_count": len(sections),
        "sections": sections,
    }


def inspect_ppt(path: Path) -> dict[str, Any]:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    presentation = Presentation(path)
    slides, totals = [], Counter()
    for slide_index, slide in enumerate(presentation.slides, start=1):
        shapes = []
        for shape_index, shape in enumerate(slide.shapes, start=1):
            # A graphic frame holding SmartArt has no shape type, and only a shape with a text frame has text.
            shape_type = shape.shape_type
            text = str(getattr(shape, "text", "") or "").strip()
            has_table, has_chart, is_picture = shape.has_table, shape.has_chart, shape_type == MSO_SHAPE_TYPE.PICTURE
            totals.update(shape=1, text=bool(text), table=has_table, chart=has_chart, picture=is_picture)
            shapes.append(
                {
                    "index": shape_index,
                    "name": shape.name,
                    "type": getattr(shape_type, "name", str(shape_type)),
                    "left": int(shape.left or 0),
                    "top": int(shape.top or 0),
                    "width": int(shape.width or 0),
                    "height": int(shape.height or 0),
                    "text": text[:300],
                    "has_table": has_table,
                    "has_chart": has_chart,
                    "is_picture": is_picture,
                }
            )

        slides.append(
            {
                "index": slide_index,
                "title": str(getattr(slide.shapes.title, "text", "")).strip() if slide.shapes.title is not None else "",
                "layout": slide.slide_layout.name,
                "shape_count": len(shapes),
                "shapes": shapes[:80],
                "notes_text": slide.notes_slide.notes_text_frame.text.strip()[:500] if slide.has_notes_slide else "",
            }
        )

    return {
        "app": "PPT",
        "file_format": "pptx",
        "file_name": path.name,
        "slide_count": len(slides),
        "slide_width": int(presentation.slide_width),
        "slide_height": int(presentation.slide_height),
        "slides": slides,
        "total_shape_count": totals["shape"],
        "total_text_shapes": totals["text"],
        "total_table_shapes": totals["table"],
        "total_chart_shapes": totals["chart"],
        "total_picture_shapes": totals["picture"],
    }


def validate_inspection_summary(summary: dict[str, Any]) -> list[str]:
    """What the initial document lacks to be a useful file at all; empty when it has it."""
    app, errors = summary["app"], []
    if app == "Excel":
        if summary["total_non_empty_cells"] < 8:
            errors.append("Excel file contains too little visible data.")
        if summary["total_styled_cells"] < 2:
            errors.append("Excel file needs basic visual formatting.")
    elif app == "Word":
        if summary["paragraph_count"] < 3:
            errors.append("Word file must contain at least three non-empty paragraphs.")
        if summary["heading_count"] < 1:
            errors.append("Word file must contain at least one heading.")
        if summary["text_character_count"] < 120:
            errors.append("Word file contains too little substantive text.")
    elif app == "PPT":
        if summary["slide_count"] < 2:
            errors.append("PPT file must contain at least two slides.")
        if summary["total_text_shapes"] < 2:
            errors.append("PPT file must contain visible text on multiple slides.")
        if (
            summary["total_picture_shapes"] + summary["total_table_shapes"] + summary["total_chart_shapes"] < 1
            and summary["total_shape_count"] <= summary["total_text_shapes"]
        ):
            errors.append("PPT file must contain a useful non-text visual anchor.")
    return errors
