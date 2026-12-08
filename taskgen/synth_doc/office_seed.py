"""Native Office objects a Python authoring library cannot create.

python-docx, openpyxl and python-pptx cannot build SmartArt, a PivotTable or a slicer from
nothing: those objects are a graph of purpose-built package parts that
only an Office application writes. A Generator asked for one either fakes it with grouped shapes
or claims a native object it did not produce, and the initial-document gate then rejects the task.

So the objects arrive pre-made. Each seed is a minimal Microsoft Office file holding one such
object in its insertion-default state, and the Generator transplants the object's parts into the
file it is building instead of synthesizing them. Only the seeds whose object a task's own
scored rules can actually read are staged, so a task never sees material it has no use for.
"""

from __future__ import annotations

import json
import random
import shutil
from pathlib import Path
from typing import Any, Mapping, Sequence

DEFAULT_OFFICE_SEED_ROOT = Path(__file__).resolve().parent / "office_seeds"
OFFICE_SEED_DIR_NAME = "office_seed"

#: The manifest is authored in Office's own vocabulary; the pipeline names PowerPoint "PPT".
_MANIFEST_APPS = {"Word": "Word", "Excel": "Excel", "PowerPoint": "PPT"}

#: Which scored rules each seeded object can serve, by substring of the rule name. A seed is
#: staged only when a selected rule matches, which is also what keeps this table honest: a
#: token that matches no rule in the catalog is a table entry with nothing behind it. A seed of
#: an object the table does not list fails staging.
OBJECT_RULE_TOKENS = {"SmartArt": ("smartart",), "PivotTable": ("pivot",), "PivotTable and Slicer": ("pivot",)}


def prepare_office_seeds(
    *, app: str, selected_rule_names: Sequence[str], workspace: Path, like: Mapping[str, Any] | None = None
) -> dict[str, Any]:
    """Copy the seeds a task's scored rules can use into workspace/office_seed, and return the index the prompts list them by.

    One variant per seeded object, so a batch spreads over the authored content variants
    instead of every task building around the same diagram. Given ``like``, an index an earlier
    call returned, the same variants are staged again: the gold document is edited from the seeds the
    initial document was built from.
    """

    def serves(seed_object: str, rule_name: str) -> bool:
        return any(token in rule_name for token in OBJECT_RULE_TOKENS[seed_object])

    seeds = json.loads((DEFAULT_OFFICE_SEED_ROOT / "manifest.json").read_text(encoding="utf8"))["seeds"]
    if like is not None:
        names = {Path(entry["file"]).name for entry in like["seeds"]}
        chosen = sorted((seed for seed in seeds if Path(seed["file"]).name in names), key=lambda seed: seed["base_id"])
    else:
        by_base: dict[str, list[dict[str, Any]]] = {}
        for seed in seeds:
            if _MANIFEST_APPS[seed["app"]] == app and any(serves(seed["object"], name) for name in selected_rule_names):
                by_base.setdefault(seed["base_id"], []).append(seed)
        chosen = [random.choice(variants) for _, variants in sorted(by_base.items())]
    if not chosen:
        return {"seeds": []}

    destination = workspace / OFFICE_SEED_DIR_NAME
    destination.mkdir(parents=True, exist_ok=True)
    for seed in chosen:
        shutil.copy2(DEFAULT_OFFICE_SEED_ROOT / seed["file"], destination / Path(seed["file"]).name)

    return {
        "seeds": [
            {
                "file": f"{OFFICE_SEED_DIR_NAME}/{Path(seed['file']).name}",
                "object": seed["object"],
                "location": seed["location"],
                "serves_rules": sorted(name for name in selected_rule_names if serves(seed["object"], name)),
                "initial_state": seed["left_at_default"],
            }
            for seed in chosen
        ]
    }
