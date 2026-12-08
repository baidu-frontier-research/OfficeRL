"""The synthetic initial document's style reference: one crawled template's page screenshots, copied into its workspace."""

import random
import shutil
from pathlib import Path
from typing import Any

from taskgen.core.office.commoncrawl_data import DEFAULT_CC_DATA_ROOT


def prepare_style_reference(*, app: str, initial_workspace: Path) -> tuple[tuple[Path, ...], dict[str, Any]]:
    """Pick one style reference uniformly and copy its screenshots into a task workspace as style_reference/01.png, ....

    A template directory with no screenshots is skipped.
    """
    templates = {template.name: sorted(template.glob("*.png")) for template in (DEFAULT_CC_DATA_ROOT / app).iterdir()}
    templates = {name: screenshots for name, screenshots in templates.items() if screenshots}
    if not templates:
        raise ValueError(f"No {app} sets under {DEFAULT_CC_DATA_ROOT / app}")
    selected_id = random.choice(sorted(templates))

    destination = initial_workspace / "style_reference"
    destination.mkdir(parents=True, exist_ok=True)
    images = tuple(destination / f"{index:02d}.png" for index in range(1, len(templates[selected_id]) + 1))
    for source, target in zip(templates[selected_id], images, strict=True):
        shutil.copy2(source, target)

    return images, {"template_id": selected_id, "app": app, "screenshots": [{"file": image.name} for image in images]}
