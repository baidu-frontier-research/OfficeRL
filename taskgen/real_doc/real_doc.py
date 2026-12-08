"""A real Office file a task is generated on: one of the documents taskgen/real_doc/fetch_real_docs.py fetched and qualified.

A synthetic initial document is a file the Generator builds with a Python library, styled after screenshots, so every one shares
its library's default template and the Generator's habits, and their XML repeats. A real document is a document someone made
in Office, kept as its author saved it: the task's input is that file, and the Generator's part is to read it and ask edits
of what it already holds.

This reads the documents -- each ``<root>/<App>/<template id>/`` holds the file beside ``source.json`` and ``profile.json``
-- and stages one in a task's initial-document workspace. It needs nothing the crawler needs, so the generator's environment
imports it.
"""

from __future__ import annotations

import json
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Any

DEFAULT_REAL_DOC_ROOT = Path(__file__).resolve().parent / "real_docs"
#: The document's profile, beside its file in the initial-document workspace, for the Generator to read.
DOC_PROFILE_FILE_NAME = "doc_profile.json"
#: The rendered pages of the document as it was fetched: what the Generator plans from and the Auditor compares against.
ORIGINAL_PAGES_DIR_NAME = "original_pages"


@dataclass(frozen=True)
class RealDoc:
    app: str
    template_id: str
    directory: Path
    file_name: str
    profile: dict[str, Any]
    source: dict[str, Any]

    @property
    def path(self) -> Path:
        return self.directory / self.file_name

    def measures(self) -> dict[str, int]:
        """What rule selection reads of the document: its object counts, and the sizes its inspection gives.

        ``drawings`` is every picture or shape a Word document places, inline or floating; ``cells`` and
        ``formula_cells`` are a workbook's non-empty and formula cells, and ``records`` the most rows one of its
        sheets holds with at least two values.
        """
        objects, inspection = dict(self.profile["objects"]), self.profile.get("inspection", {})
        measures = {
            **objects,
            "pages": self.profile.get("pages") or 0,
            "records": self.profile.get("records") or 0,
            "cells": inspection.get("total_non_empty_cells", 0),
            "formula_cells": inspection.get("total_formula_cells", 0),
        }
        if self.app == "Word":
            measures["drawings"] = objects.get("inline_images", 0) + objects.get("floating_objects", 0)
        return measures

    def manifest(self) -> dict[str, Any]:
        """What the audit records about the document a task was generated on."""
        return {
            "template_id": f"{self.app}/{self.template_id}",
            "file_name": self.file_name,
            "sha1": self.source.get("sha1"),
            "url": self.source.get("original", {}).get("url"),
            "registered_domain": self.source.get("original", {}).get("registered_domain"),
            "language": self.profile.get("language"),
            "pages": self.profile.get("pages"),
            "objects": self.profile["objects"],
        }


def load_real_docs(app: str, root: Path = DEFAULT_REAL_DOC_ROOT) -> list[RealDoc]:
    """Every document kept for ``app`` under ``root``, in template-id order."""
    docs = []
    for directory in sorted(path for path in (root / app).glob("*") if path.is_dir()):
        if not (directory / "profile.json").is_file() or not (directory / "source.json").is_file():
            continue
        source = json.loads((directory / "source.json").read_text(encoding="utf-8"))
        profile = json.loads((directory / "profile.json").read_text(encoding="utf-8"))
        if (directory / source["file_name"]).is_file():
            docs.append(
                RealDoc(
                    app=app,
                    template_id=directory.name,
                    directory=directory,
                    file_name=source["file_name"],
                    profile=profile,
                    source=source,
                )
            )
    return docs


def prepare_real_doc(doc: RealDoc, initial_workspace: Path) -> Path:
    """Copy the document into the initial-document workspace as the task's file, with its profile beside it; the copy's path.

    The Generator may edit this copy. The document itself stays where it is, which is what the initial document is checked against.
    """
    initial_workspace.mkdir(parents=True, exist_ok=True)
    target = initial_workspace / doc.file_name
    shutil.copy2(doc.path, target)
    (initial_workspace / DOC_PROFILE_FILE_NAME).write_text(
        json.dumps(doc.profile, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return target
