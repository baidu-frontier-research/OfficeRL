"""One task's Agent conversations, the Generator's and the Auditor's, and the preview broker their turns share."""

from __future__ import annotations

import json
import logging
from pathlib import Path
from typing import Any

from ..preview.broker import LibreOfficeRenderBroker
from .base import AgentBackend, TurnResult, TurnSpec, _TurnRuntime


class TaskAgentSession:
    """The conversation of each role for one generated task; each role's first turn starts it.

    Every path a turn names is already canonical: the run directory is, and the workflow builds the rest from it.
    """

    def __init__(self, backend: AgentBackend, *, task_root: Path, logger: logging.Logger) -> None:
        self._backend = backend
        self.logger = logger
        self._broker = LibreOfficeRenderBroker(task_root=task_root, timeout_seconds=backend.libreoffice_timeout)
        self._broker.__enter__()
        self._conversations = {"generator": None, "auditor": None}

    def turn(self, spec: TurnSpec[Any]) -> TurnResult[Any]:
        requested_id = self._conversations[spec.role]
        preview = spec.access.preview
        self._broker.bind(
            review_id=preview.review_id if preview else None, office_file=preview.office_file if preview else None
        )
        try:
            output, conversation_id, diagnostics = self._backend._turn(
                spec,
                _TurnRuntime(conversation_id=requested_id, broker_directory=self._broker.directory, logger=self.logger),
            )
        finally:
            self._broker.unbind()

        if requested_id is None:  # a resumed conversation keeping its id is checked by the backend
            self._conversations[spec.role] = conversation_id

        # Through JSON, so a strict model takes an array for a tuple field without coercing anything else.
        output = spec.response_model.model_validate_json(json.dumps(output))
        self.logger.info("Agent turn completed | role=%s | phase=%s", spec.role, spec.phase)
        return TurnResult(
            output=output,
            phase=spec.phase,
            diagnostics={
                "provider": self._backend.provider,
                "model": self._backend.model,
                "role": spec.role,
                "requested_conversation_id": requested_id,
                "conversation_id": conversation_id,
                **diagnostics,
            },
        )

    def __enter__(self) -> TaskAgentSession:
        return self

    def __exit__(self, *exc_info: Any) -> None:
        self._broker.__exit__(*exc_info)
