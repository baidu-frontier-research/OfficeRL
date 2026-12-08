"""Recalculate spreadsheet submissions inside the sandbox using headless LibreOffice.

Only rules registered as ``recalculated`` read the LibreOffice-saved copy; all other rules and
preservation checks read the original bytes. ``OOXMLRecalcMode=0`` forces recalculation of every
formula, and ``MAX_CONCURRENCY`` caps LibreOffice's thread pool to the sandbox's CPU quota.
"""

from __future__ import annotations

import hashlib
import json
import logging
import posixpath
import shlex
from collections.abc import Sequence

from officerl_rules.engine import rules_need_recalculation

logger = logging.getLogger(__name__)

_RECALC_DIR = "/tmp/.uni_agent_recalc"
_TIMEOUT_SECONDS = 300
#: LibreOffice's worker threads, bounded to the sandbox's CPU quota; see the module docstring.
_MAX_CONCURRENCY = 2

#: The same-format save per extension. Only spreadsheets carry computed values a rule reads.
_FILTERS = {".xlsx": "xlsx:Calc MS Excel 2007 XML"}

_PROFILE = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<oor:items xmlns:oor="http://openoffice.org/2001/registry"'
    ' xmlns:xs="http://www.w3.org/2001/XMLSchema"'
    ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
    '<item oor:path="/org.openoffice.Office.Calc/Formula/Load">'
    '<prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>\n'
    "</oor:items>\n"
)


def needs_recalculation(metadata: dict) -> bool:
    """Return True if any goal rule or preservation guard reads computed formula values."""
    suffix = posixpath.splitext(metadata["target_name"])[1].lower()
    if suffix not in _FILTERS:
        return False
    app = metadata["app"]
    task = json.loads(metadata["officerl_rules_task_json"])
    definitions = [task.get("rules", {}).get(app) or {}]
    guards = (task.get("preservation_guards") or {}).get(app)
    if guards:
        definitions.append({"groups": [{"full_score": 0.0, "logic": "AND", "rules": guards["rules"]}]})
    return any(rules_need_recalculation(app, definition) for definition in definitions)


async def recalculate(sandbox, artifacts: Sequence[bytes | None], target_name: str) -> list[bytes | None]:
    """Recalculate each artifact via LibreOffice, deduplicating identical inputs.

    Returns ``None`` for absent or unconvertible artifacts without failing the episode.
    """
    suffix = posixpath.splitext(target_name)[1].lower()
    output_filter = _FILTERS.get(suffix)
    if output_filter is None:
        return [None] * len(artifacts)
    distinct: dict[str, bytes] = {}
    keys: list[str | None] = []
    for artifact in artifacts:
        if artifact is None:
            keys.append(None)
            continue
        key = hashlib.sha256(artifact).hexdigest()[:16]
        distinct.setdefault(key, artifact)
        keys.append(key)
    if not distinct:
        return [None] * len(artifacts)

    root = shlex.quote(_RECALC_DIR)
    await sandbox.exec_shell(f"rm -rf {root}")
    await sandbox.write_file(f"{_RECALC_DIR}/profile/user/registrymodifications.xcu", _PROFILE)
    for key, artifact in distinct.items():
        await sandbox.write_file(f"{_RECALC_DIR}/in/{key}{suffix}", artifact)
    script = (
        f"cd {root} && MAX_CONCURRENCY={_MAX_CONCURRENCY} "
        f"soffice -env:UserInstallation=file://{_RECALC_DIR}/profile --headless --norestore "
        f"--nofirststartwizard --convert-to {shlex.quote(output_filter)} --outdir out in/*{suffix}"
    )
    result = await sandbox.exec_shell(script, timeout=_TIMEOUT_SECONDS)
    if result.exit_code != 0:
        logger.warning("recalculation exited %s: %s", result.exit_code, (result.stderr or "").strip()[-500:])

    recalculated: dict[str, bytes | None] = {}
    for key in distinct:
        path = f"{_RECALC_DIR}/out/{key}{suffix}"
        exists = await sandbox.exec(["test", "-f", path])
        recalculated[key] = await sandbox.read_file(path) if exists.exit_code == 0 else None
    await sandbox.exec_shell(f"rm -rf {root}")
    failed = sum(1 for value in recalculated.values() if value is None)
    if failed:
        logger.warning("recalculation produced no copy for %d of %d version(s)", failed, len(distinct))
    return [recalculated[key] if key is not None else None for key in keys]
