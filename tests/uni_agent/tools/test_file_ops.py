"""Schemas and behavior for the atomic model-facing file tools."""

from __future__ import annotations

import asyncio
import base64
import io
from pathlib import Path

import pytest

from uni_agent.sandbox.base import ExecResult
from uni_agent.tools import Toolbox
from uni_agent.tools.base import TOOL_REGISTRY
from uni_agent.tools.file_ops import EditTool, ReadTool, WriteTool
from uni_agent.tools.shell import BashTool


class _FileSandbox:
    """Filesystem-only sandbox fake; avoids starting subprocesses in unit tests."""

    async def exec(self, argv: list[str]) -> ExecResult:
        assert len(argv) == 3 and argv[0] == "test"
        path = Path(argv[2])
        matches = path.exists() if argv[1] == "-e" else path.is_dir()
        return ExecResult(exit_code=0 if matches else 1, stdout="", stderr="")

    async def read_file(self, path: str) -> bytes:
        return Path(path).read_bytes()

    async def write_file(self, path: str, content: bytes | str) -> None:
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content.encode() if isinstance(content, str) else content)


@pytest.mark.parametrize(
    ("tool_cls", "name", "properties", "required"),
    [
        (ReadTool, "Read", {"file_path", "offset", "limit"}, {"file_path"}),
        (WriteTool, "Write", {"file_path", "content"}, {"file_path", "content"}),
        (
            EditTool,
            "Edit",
            {"file_path", "old_string", "new_string", "replace_all"},
            {"file_path", "old_string", "new_string"},
        ),
        (BashTool, "Bash", {"command"}, {"command"}),
    ],
)
def test_atomic_tool_schemas(tool_cls, name, properties, required):
    schema = tool_cls(object()).schema()["function"]

    assert schema["name"] == name
    assert set(schema["parameters"]["properties"]) == properties
    assert set(schema["parameters"]["required"]) == required


def test_registry_contains_only_the_new_file_and_bash_entries():
    assert {"read", "write", "edit", "bash"}.issubset(TOOL_REGISTRY)
    assert "str_replace_editor" not in TOOL_REGISTRY
    assert "stateful_shell" not in TOOL_REGISTRY


def test_write_read_and_edit_round_trip(tmp_path):
    path = str(tmp_path / "nested" / "example.txt")
    toolbox = Toolbox.from_specs(
        [{"name": "read"}, {"name": "write"}, {"name": "edit"}],
        sandbox=_FileSandbox(),
    )

    async def run() -> None:
        written = await toolbox.call("Write", {"file_path": path, "content": "one\ntwo\nthree\nfour"})
        assert written.status == "ok"

        viewed = await toolbox.call("Read", {"file_path": path, "offset": 2, "limit": 2})
        assert viewed.status == "ok"
        assert "     2\ttwo" in viewed.text
        assert "     3\tthree" in viewed.text
        assert "one" not in viewed.text

        edited = await toolbox.call(
            "Edit",
            {"file_path": path, "old_string": "two", "new_string": "TWO"},
        )
        assert edited.status == "ok"
        assert (tmp_path / "nested" / "example.txt").read_text() == "one\nTWO\nthree\nfour"

        overwritten = await toolbox.call("Write", {"file_path": path, "content": "replacement"})
        assert overwritten.status == "ok"
        assert (tmp_path / "nested" / "example.txt").read_text() == "replacement"

    asyncio.run(run())


def test_edit_requires_unique_match_unless_replace_all_is_set(tmp_path):
    path = tmp_path / "repeated.txt"
    path.write_text("old / old / old")
    toolbox = Toolbox.from_specs([{"name": "edit"}], sandbox=_FileSandbox())

    async def run() -> None:
        ambiguous = await toolbox.call(
            "Edit",
            {"file_path": str(path), "old_string": "old", "new_string": "new"},
        )
        assert ambiguous.status == "error"
        assert "appears 3 times" in ambiguous.text

        replaced = await toolbox.call(
            "Edit",
            {
                "file_path": str(path),
                "old_string": "old",
                "new_string": "new",
                "replace_all": True,
            },
        )
        assert replaced.status == "ok"
        assert path.read_text() == "new / new / new"

    asyncio.run(run())


def test_binary_read_returns_a_runtime_error(tmp_path):
    path = tmp_path / "binary.docx"
    path.write_bytes(b"PK\x00binary")
    toolbox = Toolbox.from_specs([{"name": "read"}], sandbox=_FileSandbox())

    result = asyncio.run(toolbox.call("Read", {"file_path": str(path)}))

    assert result.status == "error"
    assert "appears to be binary" in result.text


def test_missing_atomic_argument_is_a_format_error(tmp_path):
    toolbox = Toolbox.from_specs([{"name": "write"}], sandbox=_FileSandbox())

    result = asyncio.run(toolbox.call("Write", {"file_path": str(tmp_path / "missing.txt")}))

    assert result.status == "format_error"
    assert "`content`: Field required" in result.text


def _png_bytes(size: tuple[int, int], color: tuple[int, int, int] = (10, 120, 200)) -> bytes:
    from PIL import Image

    buffer = io.BytesIO()
    Image.new("RGB", size, color).save(buffer, format="PNG")
    return buffer.getvalue()


def _read_image(tmp_path, *, name: str = "page.png", data: bytes | None = None, **read_kwargs):
    path = tmp_path / name
    path.write_bytes(data if data is not None else _png_bytes((40, 30)))
    toolbox = Toolbox.from_specs([{"name": "read", **read_kwargs}], sandbox=_FileSandbox())
    return path, toolbox, asyncio.run(toolbox.call("Read", {"file_path": str(path)}))


def test_image_read_is_a_binary_error_until_a_budget_is_configured(tmp_path):
    """The default is the behavior every existing run already has."""
    _, _, result = _read_image(tmp_path)

    assert result.status == "error"
    assert "appears to be binary" in result.text
    assert result.images == []


def test_image_read_returns_the_picture_as_a_data_url(tmp_path):
    _, _, result = _read_image(tmp_path, allow_images=True)

    assert result.status == "ok"
    assert len(result.images) == 1
    assert result.images[0].startswith("data:image/png;base64,")
    assert base64.b64decode(result.images[0].split("base64,", 1)[1]) == _png_bytes((40, 30))
    assert "40x30 px" in result.text


def test_image_formats_are_sniffed_from_content_not_the_extension():
    """Routing is by magic bytes: the name says nothing about what can be decoded."""
    from PIL import Image

    from uni_agent.tools.file_ops import _image_media_type

    jpeg = io.BytesIO()
    Image.new("RGB", (8, 8)).save(jpeg, format="JPEG")
    assert _image_media_type(jpeg.getvalue()) == "image/jpeg"
    assert _image_media_type(_png_bytes((8, 8))) == "image/png"
    assert _image_media_type(b"GIF89a" + b"\x00" * 32) == "image/gif"
    assert _image_media_type(b"BM" + b"\x00" * 32) == "image/bmp"
    assert _image_media_type(b"RIFF\x00\x00\x00\x00WEBP" + b"\x00" * 32) == "image/webp"
    assert _image_media_type(b"PK\x03\x04 a docx") is None
    assert _image_media_type(b"plain text") is None


def test_undecodable_image_reports_the_decode_failure(tmp_path):
    """A file that only looks like a PNG is an error about the image, not about text."""
    _, _, result = _read_image(tmp_path, data=b"\x89PNG\r\n\x1a\n truncated", allow_images=True)

    assert result.status == "error"
    assert "Could not decode the image" in result.text


def test_oversized_image_is_downscaled_to_the_pixel_budget(tmp_path):
    from PIL import Image

    # 200x100 = 20_000 px against a 5_000 px ceiling -> half size in each dimension.
    _, _, result = _read_image(tmp_path, data=_png_bytes((200, 100)), allow_images=True, image_max_pixels=5_000)

    assert result.status == "ok"
    assert "200x100 px, downscaled to 100x50" in result.text
    with Image.open(io.BytesIO(base64.b64decode(result.images[0].split("base64,", 1)[1]))) as shown:
        assert shown.size == (100, 50)


def test_reading_many_images_is_allowed_and_left_to_the_policy(tmp_path):
    """No ration: how often to look is the policy's call, priced by the token budget."""
    path = tmp_path / "page.png"
    path.write_bytes(_png_bytes((16, 16)))
    toolbox = Toolbox.from_specs([{"name": "read", "allow_images": True}], sandbox=_FileSandbox())

    results = [asyncio.run(toolbox.call("Read", {"file_path": str(path)})) for _ in range(5)]

    assert [result.status for result in results] == ["ok"] * 5
    assert all(len(result.images) == 1 for result in results)


def test_image_over_the_byte_limit_is_refused_before_decoding(tmp_path):
    _, _, result = _read_image(tmp_path, allow_images=True, image_max_bytes=8)

    assert result.status == "error"
    assert "too large to read" in result.text


def test_read_schema_advertises_images_only_when_they_are_enabled():
    text_only = ReadTool(object()).schema()["function"]["description"]
    with_images = ReadTool(object(), allow_images=True).schema()["function"]["description"]

    assert "image" not in text_only
    assert "PNG/JPEG" in with_images


def test_text_read_is_unchanged_when_images_are_allowed(tmp_path):
    path = tmp_path / "notes.txt"
    path.write_text("alpha\nbeta\n")
    toolbox = Toolbox.from_specs([{"name": "read", "allow_images": True}], sandbox=_FileSandbox())

    result = asyncio.run(toolbox.call("Read", {"file_path": str(path)}))

    assert result.status == "ok"
    assert result.images == []
    assert "alpha" in result.text
