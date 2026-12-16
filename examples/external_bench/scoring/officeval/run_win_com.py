# -*- coding: utf-8 -*-
"""Run COM-required OmegaUse-OfficeVal verifiers inside a dockurr/windows (winvm) container.

Invoked by ``score.py`` via Windows Task Scheduler (``schtasks /create ... /it``) so desktop
Microsoft Office COM runs inside the autologon interactive desktop session rather than an SSH
session. Mirrors the official batch runner's semantics for every staged submission directory:

  - missing dir / ``DIR_EMPTY`` / ``NO_VALID_DOC`` -> ``_build_dim1_format_failure_result``
  - otherwise -> ``core.worker.run_verifier(..., com_enabled=True)`` sequentially
  - writes ``<out_root>/<slot>/<id>.json`` (UTF-8 JSON)

The host side pre-creates every ``<out_root>/<slot>`` directory on the shared SMB mount because
``mkdir`` on ``\\host.lan\\Data`` can fail silently from Windows.
"""

from __future__ import annotations

import argparse
import datetime
import json
import sys
import time
from pathlib import Path


def _now_iso() -> str:
    return datetime.datetime.now().astimezone().isoformat()


def _write_json(path: Path, data: dict) -> None:
    payload = json.dumps(data, ensure_ascii=False, indent=1) + "\n"
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(payload, encoding="utf-8")
    for attempt in range(5):
        try:
            tmp.replace(path)
            return
        except OSError:
            if attempt == 4:
                path.write_text(payload, encoding="utf-8")
                try:
                    tmp.unlink(missing_ok=True)
                except OSError:
                    pass
                return
            time.sleep(0.2 * (attempt + 1))


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--officeval", type=Path, required=True)
    parser.add_argument("--submissions-root", type=Path, required=True)
    parser.add_argument("--out-root", type=Path, required=True)
    parser.add_argument("--ids", type=str, required=True, help="comma-separated three-digit task IDs")
    parser.add_argument("--timeout", type=int, default=600)
    args = parser.parse_args()

    sys.path.insert(0, str(args.officeval.resolve()))
    from core import config as cfg  # noqa: PLC0415
    from core.batch_runner import _build_dim1_format_failure_result  # noqa: PLC0415
    from core.document_validator import validate_documents  # noqa: PLC0415
    from core.verifier_registry import build_registry  # noqa: PLC0415
    from core.worker import run_verifier  # noqa: PLC0415

    cfg.validate_config()
    registry = build_registry()
    ids = [x.strip() for x in args.ids.split(",") if x.strip()]
    slot_dirs = sorted(p for p in args.submissions_root.iterdir() if p.is_dir())
    print(f"Found {len(slot_dirs)} submission sets, {len(ids)} COM IDs: {ids}", flush=True)

    for slot_dir in slot_dirs:
        slot_name = slot_dir.name
        out_dir = args.out_root / slot_name
        if not out_dir.is_dir():
            for _attempt in range(10):
                try:
                    out_dir.mkdir(parents=True, exist_ok=True)
                    break
                except FileExistsError:
                    if out_dir.is_dir():
                        break
                    time.sleep(0.5)
        empty = {
            issue.id_
            for issue in validate_documents(slot_dir)
            if issue.id_ is not None and issue.code in {"DIR_EMPTY", "NO_VALID_DOC"}
        }
        print(f"\n=== {slot_name} (empty/no_valid_doc={sorted(empty & set(ids))}) ===", flush=True)
        for id_ in ids:
            started = _now_iso()
            doc_dir = slot_dir / cfg.dir_name(id_)
            if id_ in empty or not doc_dir.is_dir():
                result = _build_dim1_format_failure_result(id_)
            else:
                result = run_verifier(
                    id_,
                    registry.path_for(id_),
                    doc_dir,
                    started,
                    timeout_seconds=args.timeout,
                    com_enabled=True,
                )
            _write_json(out_dir / f"{id_}.json", result)
            err = result.get("error") or ""
            if isinstance(err, str):
                err = err.replace("\n", " ")[:120]
            print(
                f"  [{slot_name}] {id_}: status={result.get('status')} dim1={result.get('dim1_pass')} "
                f"score={result.get('total_score')}/{result.get('max_score')} err={err!r}",
                flush=True,
            )

    print("\nALL_DONE", flush=True)


if __name__ == "__main__":
    main()
