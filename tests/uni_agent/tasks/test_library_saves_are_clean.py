"""Saving a pool seed through the libraries the agent is told to use trips neither content check.

The imitation gate scores a submission 0 and the schema check blocks a gold document, so an ordinary
open-and-save through python-docx, openpyxl or python-pptx must pass both, on this pool's own
seeds rather than on fixtures written to agree with the checks.
"""

from __future__ import annotations

import base64
import io
from pathlib import Path

import pytest

from officerl_rules.imitations import imitations
from officerl_rules.ooxml_schema import new_errors

POOL = Path("data/officerl_500.parquet")
SAMPLE_PER_APP = 8


def _sampled() -> list[tuple[str, bytes]]:
    pandas = pytest.importorskip("pandas")
    if not POOL.is_file():
        pytest.skip(f"seed pool {POOL} is not available")
    frame = pandas.read_parquet(POOL)
    seen: dict[str, int] = {}
    out = []
    for index in range(len(frame)):
        metadata = frame.iloc[index]["extra_info"]["tools_kwargs"]["task"]["metadata"]
        app = metadata["app"]
        if seen.get(app, 0) >= SAMPLE_PER_APP:
            continue
        seen[app] = seen.get(app, 0) + 1
        out.append((app, base64.b64decode(metadata["seed_files"][0]["content_b64"])))
    return out


def _library_save(app: str, seed: bytes) -> bytes:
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


@pytest.mark.parametrize("app,seed", _sampled() if POOL.is_file() else [], ids=lambda value: value if isinstance(value, str) else "")
def test_a_library_save_adds_no_imitation_and_no_schema_error(app, seed):
    saved = _library_save(app, seed)
    assert imitations(seed, saved) == []
    assert new_errors(seed, saved) == {}
