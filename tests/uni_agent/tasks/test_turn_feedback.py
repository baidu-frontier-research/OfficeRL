from __future__ import annotations

import json

import pytest

from uni_agent.tasks.office_rl.task import STEP_CAP_LABEL, _diagnose_episode
from uni_agent.tasks.office_rl.turn_feedback import (
    Turn,
    TurnIssue,
    diagnose_turns,
    turns_from_transcript,
)
from uni_agent.tools.base import ToolResult
from uni_agent.tools.file_ops import TRUNCATED_MESSAGE
from uni_agent.tools.shell import _format as shell_format


def _turn(observation: str, *, action: str = "python3 script.py", index: int = 0) -> Turn:
    return Turn(index=index, assistant_index=index, tool="bash", action=action, observation=observation)


def _bash_observation(exit_code: int, stdout: str = "(empty)", stderr: str = "") -> str:
    parts = [f"[exit code: {exit_code}]", "[stdout]", stdout]
    if stderr:
        parts += ["[stderr]", stderr]
    return "Observation:\n" + "\n".join(parts)


@pytest.mark.parametrize(
    ("stderr", "expected"),
    [
        ("AttributeError: 'Document' object has no attribute 'body'", TurnIssue.UNKNOWN_ATTRIBUTE),
        ("ModuleNotFoundError: No module named 'pandas'", TurnIssue.MISSING_PACKAGE),
        ('  File "<stdin>", line 24\nSyntaxError: invalid syntax', TurnIssue.INVALID_SCRIPT),
        ("IndentationError: expected an indented block", TurnIssue.INVALID_SCRIPT),
        ("NameError: name 'doc' is not defined", TurnIssue.UNDEFINED_NAME),
        ("KeyError: 'Colorful Grid'", TurnIssue.UNKNOWN_KEY),
        ("TypeError: save() takes 2 positional arguments", TurnIssue.BAD_ARGUMENTS),
        ("ValueError: invalid literal for int()", TurnIssue.INVALID_VALUE),
        ("FileNotFoundError: [Errno 2] No such file or directory: '/workspace/x.docx'", TurnIssue.MISSING_PATH),
        ("lxml.etree.XMLSyntaxError: Opening and ending tag mismatch", TurnIssue.MALFORMED_XML),
        ("bash: soffice: command not found", TurnIssue.COMMAND_NOT_FOUND),
        ("bash: warning: here-document at line 27 delimited by end-of-file", TurnIssue.INVALID_SCRIPT),
        ("Killed", TurnIssue.RUNTIME_FAILURE),
    ],
)
def test_failing_turn_is_labelled_by_its_error_signature(stderr, expected):
    (diagnosis,) = diagnose_turns([_turn(_bash_observation(1, stderr=stderr))])

    assert diagnosis.issue is expected
    assert diagnosis.evidence


def test_importing_a_missing_symbol_is_a_guessed_name_not_a_missing_package():
    stderr = "ImportError: cannot import name 'RD_NUM_LABEL_TYPES' from 'docx.enum.style'"

    (diagnosis,) = diagnose_turns([_turn(_bash_observation(1, stderr=stderr))])

    assert diagnosis.issue is TurnIssue.UNKNOWN_ATTRIBUTE


def test_chained_traceback_reports_the_exception_that_escaped():
    stderr = (
        "Traceback (most recent call last):\n"
        '  File "/tmp/s.py", line 3, in <module>\n'
        "    doc.body\n"
        "AttributeError: 'Document' object has no attribute 'body'\n"
        "During handling of the above exception, another exception occurred:\n"
        "KeyError: 'Table Grid'"
    )

    (diagnosis,) = diagnose_turns([_turn(_bash_observation(1, stderr=stderr))])

    assert diagnosis.issue is TurnIssue.UNKNOWN_KEY
    assert "Table Grid" in diagnosis.evidence


def test_successful_turn_is_not_labelled():
    assert diagnose_turns([_turn(_bash_observation(0, stdout="total paragraphs: 113"))]) == []


def test_rejected_tool_call_and_timeout_are_labelled():
    rejected = _turn("Observation:\nInvalid action: function 'python' is not defined in the tools list.")
    timed_out = _turn(
        "Observation:\nThe command was cancelled because it took more than 120 seconds. Please try a "
        "different command that completes more quickly.",
        index=1,
    )

    issues = [diagnosis.issue for diagnosis in diagnose_turns([rejected, timed_out])]

    assert issues == [TurnIssue.TOOL_CALL_FORMAT, TurnIssue.COMMAND_TIMEOUT]


def test_repeated_command_is_labelled_only_on_the_later_turn():
    first = _turn(_bash_observation(0), action="python3 -c 'print(1)'", index=0)
    repeat = _turn(_bash_observation(0), action="python3  -c 'print(1)'", index=1)

    (diagnosis,) = diagnose_turns([first, repeat])

    assert diagnosis.turn.index == 1
    assert diagnosis.issue is TurnIssue.REPEATED_ACTION
    assert diagnosis.evidence == "1"


def test_error_suppression_is_labelled_even_when_the_command_succeeds():
    suppressed = _turn(_bash_observation(0), action="python3 fix.py 2>/dev/null")

    (diagnosis,) = diagnose_turns([suppressed])

    assert diagnosis.issue is TurnIssue.ERROR_SUPPRESSED


def _clipped_bash(exit_code: int, stderr: str = "") -> str:
    # The Bash tool's own formatter, so the detector is pinned to the marker the tool really emits.
    return "Observation:\n" + shell_format("x" * 9_000, stderr, exit_code)


def test_a_clipped_output_is_labelled_on_a_turn_that_worked():
    (diagnosis,) = diagnose_turns([_turn(_clipped_bash(0))])

    assert diagnosis.issue is TurnIssue.OUTPUT_CLIPPED
    assert diagnosis.evidence.startswith("<stdout clipped: 1000 characters elided")


def test_a_clipped_output_is_labelled_alongside_the_turns_own_label():
    stderr = "AttributeError: 'Document' object has no attribute 'body'"
    failed = _turn(_clipped_bash(1, stderr=stderr), action="python3 dump.py", index=0)
    repeat = _turn(_clipped_bash(0), action="python3 list.py", index=1)
    again = _turn(_clipped_bash(0), action="python3 list.py", index=2)

    issues = [(diagnosis.turn.index, diagnosis.issue) for diagnosis in diagnose_turns([failed, repeat, again])]

    assert issues == [
        (0, TurnIssue.UNKNOWN_ATTRIBUTE),
        (0, TurnIssue.OUTPUT_CLIPPED),
        (1, TurnIssue.OUTPUT_CLIPPED),
        (2, TurnIssue.REPEATED_ACTION),
        (2, TurnIssue.OUTPUT_CLIPPED),
    ]


def test_an_output_within_the_limit_or_a_clipped_stderr_is_not_labelled_clipped():
    at_limit = _turn("Observation:\n" + shell_format("x" * 8_000, "", 0))
    long_error = _turn("Observation:\n" + shell_format("ok", "Killed\n" * 1_000, 1), index=1)

    issues = [diagnosis.issue for diagnosis in diagnose_turns([at_limit, long_error])]

    assert issues == [TurnIssue.RUNTIME_FAILURE]


def test_reads_clip_and_the_observation_safeguard_are_labelled_clipped():
    read_clip = _turn(
        f"Observation:\nHere's the result of reading x.txt:\n     1\t{'y' * 50}{TRUNCATED_MESSAGE}\n", action="read x.txt"
    )
    safeguard = _turn(ToolResult(text="z" * 30_000).to_observation(), action="read y.txt", index=1)

    issues = [diagnosis.issue for diagnosis in diagnose_turns([read_clip, safeguard])]

    assert issues == [TurnIssue.OUTPUT_CLIPPED, TurnIssue.OUTPUT_CLIPPED]


def test_a_real_failure_outranks_repetition():
    stderr = "AttributeError: 'Document' object has no attribute 'body'"
    first = _turn(_bash_observation(1, stderr=stderr), action="python3 probe.py", index=0)
    repeat = _turn(_bash_observation(1, stderr=stderr), action="python3 probe.py", index=1)

    issues = [diagnosis.issue for diagnosis in diagnose_turns([first, repeat])]

    assert issues == [TurnIssue.UNKNOWN_ATTRIBUTE, TurnIssue.UNKNOWN_ATTRIBUTE]


def test_turns_from_transcript_pairs_calls_with_observations():
    transcript = [
        {"role": "user", "content": "edit the document"},
        {
            "role": "assistant",
            "content": "let me look",
            "tool_calls": [
                {"id": "a", "function": {"name": "bash", "arguments": json.dumps({"command": "ls /workspace"})}},
                {"id": "b", "function": {"name": "bash", "arguments": json.dumps({"command": "file x.docx"})}},
            ],
        },
        {"role": "tool", "tool_call_id": "a", "content": _bash_observation(0, stdout="x.docx")},
        {
            "role": "tool",
            "tool_call_id": "b",
            "content": _bash_observation(1, stderr="NameError: name 'f' is undefined"),
        },
    ]

    turns = turns_from_transcript(transcript)

    assert [turn.action for turn in turns] == ["ls /workspace", "file x.docx"]
    assert [turn.assistant_index for turn in turns] == [0, 0]
    assert [diagnosis.issue for diagnosis in diagnose_turns(turns)] == [TurnIssue.UNDEFINED_NAME]


def test_diagnose_episode_reports_assistant_ordinals_and_a_tally():
    def call(command: str) -> dict:
        return {"id": command, "function": {"name": "bash", "arguments": json.dumps({"command": command})}}

    transcript = [
        {"role": "system", "content": "you are an agent"},
        {"role": "assistant", "tool_calls": [call("python3 a.py")]},
        {"role": "tool", "content": _bash_observation(1, stderr="AttributeError: no attribute 'body'")},
        {"role": "assistant", "tool_calls": [call("python3 b.py")]},
        {"role": "tool", "content": _bash_observation(0, stdout="ok")},
        {"role": "assistant", "tool_calls": [call("python3 c.py")]},
        {"role": "tool", "content": _bash_observation(1, stderr="SyntaxError: invalid syntax")},
    ]

    flagged_count, counts, labels = _diagnose_episode(transcript)

    assert flagged_count == 2  # the healthy middle turn is not counted
    assert counts == {"invalid_script": 1, "unknown_attribute": 1}
    # The complete diagnosis, one entry per (turn, issue): what the trainer charges per turn.
    assert [label["assistant_index"] for label in labels] == [0, 2]
    assert {label["issue"] for label in labels} == {"invalid_script", "unknown_attribute"}


@pytest.mark.parametrize("termination_reason", ["finished", "timeout_limit", "token_limit", None])
def test_only_the_step_cap_earns_the_episode_label(termination_reason):
    def call(command: str) -> dict:
        return {"id": command, "function": {"name": "bash", "arguments": json.dumps({"command": command})}}

    transcript = [
        {"role": "assistant", "tool_calls": [call("python3 a.py")]},
        {"role": "tool", "content": _bash_observation(0, stdout="ok")},
        {"role": "assistant", "content": "done"},
    ]

    *_, labels = _diagnose_episode(transcript, termination_reason=termination_reason)

    assert labels == []


def test_an_episode_that_hit_the_step_cap_is_labelled_on_its_last_assistant_message():
    from verl.trainer.ppo.turn_rewards import STEP_CAP_LABEL as TRAINER_STEP_CAP_LABEL
    from verl.trainer.ppo.turn_rewards import TURN_ISSUE_BITS

    def call(command: str) -> dict:
        return {"id": command, "function": {"name": "bash", "arguments": json.dumps({"command": command})}}

    transcript = [
        {"role": "system", "content": "you are an agent"},
        {"role": "assistant", "tool_calls": [call("python3 a.py")]},
        {"role": "tool", "content": _bash_observation(1, stderr="SyntaxError: invalid syntax")},
        {"role": "assistant", "tool_calls": [call("python3 b.py")]},
        {"role": "tool", "content": _bash_observation(0, stdout="ok")},
        {"role": "assistant", "tool_calls": [call("python3 c.py")]},
        {"role": "tool", "content": _bash_observation(0, stdout="ok")},
    ]

    flagged_count, counts, labels = _diagnose_episode(transcript, termination_reason="max_steps")

    assert {"assistant_index": 2, "issue": STEP_CAP_LABEL} in labels
    assert [label for label in labels if label["issue"] != STEP_CAP_LABEL] == [
        {"assistant_index": 0, "issue": "invalid_script"}
    ]
    assert flagged_count == 1
    assert counts == {"invalid_script": 1}
    assert STEP_CAP_LABEL in TURN_ISSUE_BITS
    assert STEP_CAP_LABEL == TRAINER_STEP_CAP_LABEL


def test_a_clipped_failure_is_labelled_for_both():
    call = {"id": "a", "function": {"name": "bash", "arguments": json.dumps({"command": "python3 dump.py"})}}
    transcript = [
        {"role": "assistant", "tool_calls": [call]},
        {"role": "tool", "content": _clipped_bash(1, stderr="AttributeError: no attribute 'body'")},
    ]

    flagged_count, counts, labels = _diagnose_episode(transcript)

    assert flagged_count == 1  # one message, however many labels it carries
    assert counts == {"output_clipped": 1, "unknown_attribute": 1}
    assert labels == [
        {"assistant_index": 0, "issue": "output_clipped"},
        {"assistant_index": 0, "issue": "unknown_attribute"},
    ]
