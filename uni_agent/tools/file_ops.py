"""Atomic ``Read`` / ``Write`` / ``Edit`` tools over the sandbox data plane.

The model chooses one operation directly and each operation publishes only the
parameters it accepts.  This keeps conditional command dispatch out of the tool
schema while the actual file I/O remains provider-independent.
"""

from __future__ import annotations

import base64
import io
from typing import TYPE_CHECKING, Any, ClassVar

from pydantic import BaseModel, Field

from .base import Tool, ToolError, ToolResult, register_tool

if TYPE_CHECKING:
    from uni_agent.sandbox import SandboxBackend

SNIPPET_LINES = 4
MAX_RESPONSE_LEN = 16_000
TRUNCATED_MESSAGE = (
    "<response clipped><NOTE>Only part of this file is shown. "
    "Call Read again with an offset and limit to inspect a smaller range.</NOTE>"
)

#: Leading bytes that identify a raster image, mapped to the media type the data
#: URL announces. Sniffed from content rather than the extension: what matters is
#: whether the policy's vision tower can decode it, which the name does not say.
IMAGE_SIGNATURES: tuple[tuple[bytes, str], ...] = (
    (b"\x89PNG\r\n\x1a\n", "image/png"),
    (b"\xff\xd8\xff", "image/jpeg"),
    (b"GIF87a", "image/gif"),
    (b"GIF89a", "image/gif"),
    (b"BM", "image/bmp"),
)

BINARY_READ_ERROR = "File appears to be binary: {path}. Use Bash and a format-specific library to inspect it."


async def _exists(sandbox: SandboxBackend, path: str) -> bool:
    return (await sandbox.exec(["test", "-e", path])).exit_code == 0


async def _is_dir(sandbox: SandboxBackend, path: str) -> bool:
    return (await sandbox.exec(["test", "-d", path])).exit_code == 0


async def _read_bytes(sandbox: SandboxBackend, path: str) -> bytes:
    """The file's bytes, with the two failures that are the caller's fault named."""
    if not await _exists(sandbox, path):
        raise ToolError(f"File does not exist: {path}")
    if await _is_dir(sandbox, path):
        raise ToolError(f"Path is a directory, not a file: {path}. Use Bash to list directories.")
    return await sandbox.read_file(path)


def _decode_text(data: bytes, path: str) -> str:
    if b"\x00" in data:
        raise ToolError(BINARY_READ_ERROR.format(path=path))
    return data.decode("utf-8", errors="replace").expandtabs()


async def _read_text(sandbox: SandboxBackend, path: str) -> str:
    return _decode_text(await _read_bytes(sandbox, path), path)


def _image_media_type(data: bytes) -> str | None:
    """The media type of a raster image, or ``None`` for anything else.

    WebP is a RIFF container, so it is the one format whose marker is not a
    prefix and is checked separately.
    """
    for signature, media_type in IMAGE_SIGNATURES:
        if data.startswith(signature):
            return media_type
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "image/webp"
    return None


def _fit_image(data: bytes, media_type: str, max_pixels: int) -> tuple[bytes, str, tuple[int, int], tuple[int, int]]:
    """Downscale an image to a pixel budget, returning ``(bytes, media type, original, shown)``.

    Pixels are the unit because visual tokens are: a Qwen-VL tower turns each
    ``(patch_size * merge_size)`` square into one token, so a pixel ceiling *is* a
    token ceiling. An image already inside the budget is passed through untouched --
    re-encoding it would cost quality and bytes to arrive at the same picture.
    """
    from PIL import Image  # lazy: only a run that returns an image needs Pillow

    try:
        with Image.open(io.BytesIO(data)) as image:
            original = image.size
            width, height = original
            if width * height <= max_pixels:
                return data, media_type, original, original
            scale = (max_pixels / (width * height)) ** 0.5
            shown = (max(1, int(width * scale)), max(1, int(height * scale)))
            # Convert before resampling: LANCZOS over a palette image interpolates
            # palette *indices*, which produces colors that were never in the file.
            resized = image.convert("RGB").resize(shown, Image.LANCZOS)
    except OSError as exc:
        raise ToolError(f"Could not decode the image: {exc}") from None
    buffer = io.BytesIO()
    resized.save(buffer, format="PNG")
    return buffer.getvalue(), "image/png", original, shown


def _numbered_output(content: str, descriptor: str, *, first_line: int = 1) -> str:
    if len(content) > MAX_RESPONSE_LEN:
        content = content[:MAX_RESPONSE_LEN] + TRUNCATED_MESSAGE
    lines = content.split("\n")
    numbered = "\n".join(f"{line_number:6}\t{line}" for line_number, line in enumerate(lines, first_line))
    return f"Here's the result of reading {descriptor}:\n{numbered}\n"


class ReadArguments(BaseModel):
    file_path: str = Field(description="The absolute path to the text file to read.")
    offset: int | None = Field(
        default=None,
        ge=1,
        description="The 1-based line number to start reading from. Defaults to the first line.",
    )
    limit: int | None = Field(
        default=None,
        ge=1,
        description="The maximum number of lines to return. Defaults to the remainder of the file.",
    )


class ReadConfig(BaseModel):
    """Whether this Read may answer with a picture, and how big one picture may get.

    There is deliberately no cap on *how many* images an episode reads. How often
    to look at a rendering is a judgement the policy has to make -- pages differ,
    and so does how much is left to check -- and a counter that runs out mid-episode
    teaches the wrong lesson: not "looking costs context" but "looking is forbidden
    from turn N". The cost is already priced. Every image's tokens land in the
    prompt and count against ``model.max_total_tokens``, which the ReAct loop
    already enforces, so an episode that renders everything runs out of room to
    finish. That is the signal to learn from.
    """

    allow_images: bool = Field(
        default=False,
        description="Let Read answer with a picture when the file is one. Off by default, and "
        "this is a capability switch rather than a policy knob: a text-only policy has no way to "
        "receive image content parts, so only a run whose model has a vision tower may turn it on.",
    )
    image_max_pixels: int = Field(
        default=1_638_400,
        gt=0,
        description="Pixel ceiling per image; a larger one is downscaled to fit, preserving aspect "
        "ratio. A Qwen-VL visual token covers (patch_size * merge_size) ** 2 pixels -- 1024 for "
        "Qwen3.5's 16px patches at merge size 2 -- so this default is about 1600 visual tokens, "
        "roughly one 144-DPI A4 page.",
    )
    image_max_bytes: int = Field(
        default=32 * 1024 * 1024,
        gt=0,
        description="Refuse to decode an image file larger than this, before it reaches Pillow.",
    )


@register_tool("read")
class ReadTool(Tool):
    """Read a file as text, or -- when ``allow_images`` is set -- as a picture.

    The image branch exists so a policy can look at a rendering (a page rasterized
    out of a document, a chart) rather than infer it from markup. It is off by
    default: turning it on changes what the model is shown, and only a run whose
    policy has a vision tower can make anything of it.
    """

    name = "Read"
    description = (
        "Read a text file. Use offset and limit for large files. "
        "Use Bash and the appropriate library for binary files such as DOCX, XLSX, and PPTX."
    )
    args_model = ReadArguments
    config_model = ReadConfig

    #: Description used instead of the text-only one when images are enabled, so the
    #: schema the policy sees never advertises a capability this instance won't honor.
    image_description: ClassVar[str] = (
        "Read a text file, or a PNG/JPEG/GIF/BMP/WebP image file to look at it directly. "
        "Use offset and limit for large text files. Use Bash and the appropriate library for "
        "other binary files such as DOCX, XLSX, and PPTX -- to see one of those, render it to "
        "an image first (for example with LibreOffice and pdftoppm) and Read that."
    )

    def schema(self) -> dict:
        schema = super().schema()
        if self.config is not None and self.config.allow_images:
            schema["function"]["description"] = self.image_description
        return schema

    async def run(self, args: dict[str, Any], *, timeout: float | None = None) -> ToolResult:
        file_path = args["file_path"]
        data = await _read_bytes(self.sandbox, file_path)

        media_type = _image_media_type(data)
        if media_type is not None:
            return self._image_result(file_path, data, media_type)

        content = _decode_text(data, file_path)
        lines = content.split("\n")
        start = (args.get("offset") or 1) - 1
        if start >= len(lines):
            raise ToolError(f"Offset {start + 1} exceeds the file's {len(lines)} lines: {file_path}")

        limit = args.get("limit")
        selected = lines[start:] if limit is None else lines[start : start + limit]
        return ToolResult(text=_numbered_output("\n".join(selected), file_path, first_line=start + 1))

    def _image_result(self, file_path: str, data: bytes, media_type: str) -> ToolResult:
        """Turn image bytes into a result carrying the picture, or say why it cannot.

        Every refusal below is a :class:`ToolError` rather than a silent text
        fallback: a policy that asked to look at something and got prose back
        cannot tell that it never saw the picture.
        """
        config: ReadConfig = self.config  # type: ignore[assignment]
        if not config.allow_images:
            raise ToolError(BINARY_READ_ERROR.format(path=file_path))
        if len(data) > config.image_max_bytes:
            raise ToolError(
                f"Image file is too large to read: {len(data)} bytes exceeds the "
                f"{config.image_max_bytes}-byte limit. Render or crop a smaller one."
            )

        payload, payload_type, original, shown = _fit_image(data, media_type, config.image_max_pixels)
        url = f"data:{payload_type};base64,{base64.b64encode(payload).decode()}"
        size = f"{original[0]}x{original[1]} px"
        if shown != original:
            # Say so: a policy reading fine print needs to know it is looking at a
            # reduction, so that it crops and re-reads instead of trusting a blur.
            size += f", downscaled to {shown[0]}x{shown[1]}"
        return ToolResult(text=f"Read {file_path} as an image ({size}).", images=[url])


class WriteArguments(BaseModel):
    file_path: str = Field(description="The absolute path of the file to write.")
    content: str = Field(description="The complete content to write to the file.")


@register_tool("write")
class WriteTool(Tool):
    name = "Write"
    description = "Create or overwrite a text file with the supplied content. Parent directories are created as needed."
    args_model = WriteArguments

    async def run(self, args: dict[str, Any], *, timeout: float | None = None) -> ToolResult:
        file_path = args["file_path"]
        if await _is_dir(self.sandbox, file_path):
            raise ToolError(f"Path is a directory, not a file: {file_path}")
        await self.sandbox.write_file(file_path, args["content"])
        return ToolResult(text=f"File written successfully: {file_path}")


class EditArguments(BaseModel):
    file_path: str = Field(description="The absolute path of the text file to edit.")
    old_string: str = Field(description="The exact text to replace. It must be non-empty.")
    new_string: str = Field(description="The replacement text. Use an empty string to delete old_string.")
    replace_all: bool = Field(
        default=False,
        description="Replace every occurrence of old_string. By default old_string must occur exactly once.",
    )


@register_tool("edit")
class EditTool(Tool):
    name = "Edit"
    description = (
        "Replace exact text in an existing text file. By default the old text must occur exactly once; "
        "set replace_all to replace every occurrence."
    )
    args_model = EditArguments

    async def run(self, args: dict[str, Any], *, timeout: float | None = None) -> ToolResult:
        file_path = args["file_path"]
        old_string = args["old_string"]
        new_string = args["new_string"]
        replace_all = args.get("replace_all", False)

        if not old_string:
            raise ToolError("Parameter `old_string` must be a non-empty string.")
        if old_string == new_string:
            raise ToolError("No edit was made because old_string and new_string are identical.")

        content = await _read_text(self.sandbox, file_path)
        occurrences = content.count(old_string)
        if occurrences == 0:
            raise ToolError(f"old_string does not appear verbatim in {file_path}.")
        if occurrences > 1 and not replace_all:
            raise ToolError(
                f"old_string appears {occurrences} times in {file_path}; provide more context or set replace_all=true."
            )

        first_replacement_line = content[: content.index(old_string)].count("\n")
        updated = content.replace(old_string, new_string, -1 if replace_all else 1)
        await self.sandbox.write_file(file_path, updated)

        updated_lines = updated.split("\n")
        replacement_lines = max(1, new_string.count("\n") + 1)
        snippet_start = max(0, first_replacement_line - SNIPPET_LINES)
        snippet_end = min(len(updated_lines), first_replacement_line + replacement_lines + SNIPPET_LINES)
        snippet = "\n".join(updated_lines[snippet_start:snippet_end])
        count = occurrences if replace_all else 1
        message = f"Replaced {count} occurrence{'s' if count != 1 else ''} in {file_path}.\n"
        message += _numbered_output(snippet, f"a snippet of {file_path}", first_line=snippet_start + 1)
        return ToolResult(text=message)
