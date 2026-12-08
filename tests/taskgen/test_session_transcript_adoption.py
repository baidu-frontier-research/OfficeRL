from __future__ import annotations

import tempfile
import unittest
import uuid
from pathlib import Path

from taskgen.core.agents.claude import (
    _adopt_session_transcript,
    _session_project_dir,
)


class SessionProjectDirTests(unittest.TestCase):
    """The transcript directory has to match the one Claude Code derives.

    A wrong slug fails silently: the resume simply does not find the
    conversation, which is the very breakage this mapping exists to avoid.
    """

    def test_slug_replaces_every_separator_character(self) -> None:
        directory = _session_project_dir(Path("/config"), Path("/root/.cache/slug_Test.v1-x/work_dir.a_b"))
        # Observed from the CLI itself: slashes, dots and underscores all
        # collapse to a dash, and case survives.
        self.assertEqual(directory.name, "-root--cache-slug-Test-v1-x-work-dir-a-b")


class AdoptSessionTranscriptTests(unittest.TestCase):
    """A Generator keeps its conversation when a phase moves it to a sibling.

    taskgen.core resumes one Generator conversation across BUILD_INITIAL and
    BUILD_GOLD, but those phases run in different workspaces, and Claude Code
    stores transcripts per workspace.
    """

    def setUp(self) -> None:
        self._config_home = tempfile.TemporaryDirectory()
        self.config_dir = Path(self._config_home.name)
        self._task = tempfile.TemporaryDirectory()
        self.task_root = Path(self._task.name)
        self.initial = self.task_root / "initial"
        self.gold = self.task_root / "gold"
        self.initial.mkdir()
        self.gold.mkdir()
        self.session_id = str(uuid.uuid4())

    def tearDown(self) -> None:
        self._config_home.cleanup()
        self._task.cleanup()

    def write_transcript(self, workspace: Path, body: str = '{"type":"user"}\n') -> Path:
        directory = _session_project_dir(self.config_dir, workspace)
        directory.mkdir(parents=True, exist_ok=True)
        transcript = directory / f"{self.session_id}.jsonl"
        transcript.write_text(body, encoding="utf-8")
        return transcript

    def adopted_path(self, workspace: Path) -> Path:
        return _session_project_dir(self.config_dir, workspace) / f"{self.session_id}.jsonl"

    def test_transcript_follows_the_generator_to_the_next_workspace(self) -> None:
        self.write_transcript(self.initial, '{"type":"user","text":"plan"}\n')

        source = _adopt_session_transcript(self.config_dir, self.session_id, self.gold)

        self.assertIsNotNone(source)
        adopted = self.adopted_path(self.gold)
        self.assertTrue(adopted.is_file())
        self.assertEqual(adopted.read_text(encoding="utf-8"), '{"type":"user","text":"plan"}\n')

    def test_resume_inside_the_same_workspace_moves_nothing(self) -> None:
        self.write_transcript(self.initial)

        self.assertIsNone(_adopt_session_transcript(self.config_dir, self.session_id, self.initial))

    def test_adoption_is_idempotent(self) -> None:
        self.write_transcript(self.initial)
        _adopt_session_transcript(self.config_dir, self.session_id, self.gold)

        self.assertIsNone(_adopt_session_transcript(self.config_dir, self.session_id, self.gold))

    def test_absent_conversation_is_left_to_the_cli(self) -> None:
        # Nothing to carry: the CLI reports the missing conversation itself, and
        # inventing an empty transcript here would hide a real fault.
        self.assertIsNone(_adopt_session_transcript(self.config_dir, self.session_id, self.gold))
        self.assertFalse(self.adopted_path(self.gold).exists())

    def test_another_tasks_conversation_is_never_adopted(self) -> None:
        self.write_transcript(self.initial)
        with tempfile.TemporaryDirectory() as other_task:
            other_gold = Path(other_task) / "gold"
            other_gold.mkdir()

            self.assertIsNone(_adopt_session_transcript(self.config_dir, self.session_id, other_gold))


if __name__ == "__main__":
    unittest.main()
