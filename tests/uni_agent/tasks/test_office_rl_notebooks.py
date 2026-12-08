"""The data notebook under examples/office_rl stays runnable against the library it calls.

Every code cell must compile, and every name called through ``pool.`` must still exist.
"""

from __future__ import annotations

import ast
import json
import re
from pathlib import Path

import pytest

from uni_agent.tasks.office_rl import pool

NOTEBOOKS = sorted(Path("examples/office_rl").glob("*.ipynb"))
LIBRARIES = {"pool": pool}


def _code(notebook: Path) -> list[str]:
    cells = json.loads(notebook.read_text(encoding="utf-8"))["cells"]
    return ["".join(cell["source"]) for cell in cells if cell["cell_type"] == "code"]


def test_the_data_step_is_the_pool_notebook():
    assert [path.name for path in NOTEBOOKS] == ["pool.ipynb"]


@pytest.mark.parametrize("notebook", NOTEBOOKS, ids=lambda path: path.name)
def test_every_cell_compiles_and_every_library_name_exists(notebook):
    missing = []
    for index, source in enumerate(_code(notebook)):
        ast.parse(source, filename=f"{notebook.name}[{index}]")
        for library, attribute in re.findall(r"\b(pool)\.([a-zA-Z_]+)\b", source):
            if not hasattr(LIBRARIES[library], attribute):
                missing.append(f"{library}.{attribute}")
    assert missing == [], f"{notebook.name} calls names the library no longer has: {missing}"
