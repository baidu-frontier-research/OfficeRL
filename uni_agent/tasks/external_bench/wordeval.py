"""WordEval as an ``external_bench`` pool: its 546 atomic and 96 compositional cases.

WordEval's solver-facing package (``scripts/export_wordeval_inputs.py``) is one folder per case
holding ``input.docx`` and ``instruction.txt``; the solver saves its answer as ``pred.docx`` in that
folder, and ``scripts/evaluate_wordeval.py`` reads ``{track}/{case_id}/pred.docx``. The episode gets
that folder at ``/workspace``, the instruction verbatim and one note on where the files are:

    /workspace/input.docx         the case's input document, byte for byte
    /workspace/instruction.txt    the instruction, as the exporter writes it
    /workspace/pred.docx          what is read back

Like the exporter, the builder reads ``cases.jsonl`` only, never ``oracle.jsonl``, ``references/``
or the metadata, so the pool holds no evaluator material. The inputs are in the checkout's history
and are referenced in place, with their digests.
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

from .pool import make_row

BENCHMARK = "wordeval"
WORKSPACE = "/workspace"
TRACKS = ("atomic", "compositional")

NOTE = f"The document is {WORKSPACE}/input.docx. Save the edited document as {WORKSPACE}/pred.docx."


def build_rows(root: str | Path, tracks: tuple[str, ...] = TRACKS) -> list[dict]:
    """One row per case of ``wordeval/<track>/cases.jsonl``, track by track, in file order."""
    root = Path(root)
    rows = []
    for track in tracks:
        track_dir = root / "wordeval" / track
        for line in (track_dir / "cases.jsonl").read_text(encoding="utf-8").splitlines():
            if not line.strip():
                continue
            case = json.loads(line)
            source = track_dir / case["input_document"]
            instruction = case.get("instruction", "")
            rows.append(
                make_row(
                    benchmark=BENCHMARK,
                    instance_id=case["case_id"],
                    user_message=instruction.strip() + "\n\n" + NOTE,
                    seed_files={f"{WORKSPACE}/instruction.txt": instruction.encode("utf-8")},
                    host_files={f"{WORKSPACE}/input.docx": source},
                    collect=[f"{WORKSPACE}/pred.docx"],
                    track=track,
                    record={
                        "track": track,
                        "input_file": f"wordeval/{track}/{case['input_document']}",
                        "input_sha256": hashlib.sha256(source.read_bytes()).hexdigest(),
                    },
                )
            )
    return rows
