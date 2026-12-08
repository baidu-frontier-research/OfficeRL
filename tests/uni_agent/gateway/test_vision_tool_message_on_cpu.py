"""An image a tool returns survives the policy's own chat template and processor.

Everything else about the image path is checked against fakes; this is the one
claim a fake cannot make, because it is a claim about *this* model's template:
that a tool message carrying picture content parts renders the vision
placeholders inside its ``<tool_response>`` block rather than dropping them or
raising. It skips when the model's artifacts are not in the local cache.
"""

from __future__ import annotations

import asyncio
import pathlib

import pytest

from uni_agent.gateway.session.codec import flatten_vision_url_blocks
from uni_agent.sandbox.base import ExecResult
from uni_agent.tools import Toolbox

MODEL = "Qwen/Qwen3.5-9B"
#: One 144-DPI A4 page, the shape a document rendering actually arrives in.
PAGE_SIZE = (1191, 1684)


class _FileSandbox:
    async def exec(self, argv: list[str]) -> ExecResult:
        path = pathlib.Path(argv[2])
        matches = path.exists() if argv[1] == "-e" else path.is_dir()
        return ExecResult(exit_code=0 if matches else 1, stdout="", stderr="")

    async def read_file(self, path: str) -> bytes:
        return pathlib.Path(path).read_bytes()


@pytest.fixture(scope="module")
def processor():
    pytest.importorskip("qwen_vl_utils")
    from verl.utils.tokenizer import hf_processor

    try:
        # The trainer builds the processor this way, and the binding matters: it is
        # what attaches `get_rope_index`, which a bare AutoProcessor does not have.
        loaded = hf_processor(MODEL)
    except Exception as exc:  # no local cache, no network
        pytest.skip(f"{MODEL} processor unavailable: {exc}")
    if loaded is None:
        pytest.skip(f"{MODEL} has no processor (text-only checkout)")
    return loaded


@pytest.fixture
def page(tmp_path):
    from PIL import Image

    path = tmp_path / "page.png"
    Image.new("RGB", PAGE_SIZE, (250, 250, 245)).save(path)
    return path


def _tool_message(page: pathlib.Path, **read_kwargs) -> dict:
    toolbox = Toolbox.from_specs([{"name": "read", "allow_images": True, **read_kwargs}], sandbox=_FileSandbox())
    result = asyncio.run(toolbox.call("Read", {"file_path": str(page)}))
    assert result.status == "ok", result.text
    return {"role": "tool", "tool_call_id": "c1", "name": "Read", "content": result.to_content()}


def _conversation(tool_message: dict) -> list[dict]:
    return [
        {"role": "user", "content": "Look at the rendered page."},
        {
            "role": "assistant",
            "content": "Rendering it.",
            "tool_calls": [{"id": "c1", "type": "function", "function": {"name": "Read", "arguments": {}}}],
        },
        tool_message,
    ]


def _visual_tokens(processor, images) -> int:
    """How many tokens the vision tower spends on ``images`` -- the cost the budget rations."""
    from uni_agent.framework.multi_modal_postprocess import compute_multi_modal_inputs

    input_ids = processor(text=["x"], images=images, return_tensors="pt")["input_ids"]
    grid = compute_multi_modal_inputs(processor, input_ids, {"images": images})["image_grid_thw"][0]
    merge = processor.image_processor.merge_size
    return int(grid.prod()) // (merge * merge)


def _extracted_images(processor, messages):
    from qwen_vl_utils import process_vision_info

    images, _videos = process_vision_info(
        flatten_vision_url_blocks(messages),
        image_patch_size=processor.image_processor.patch_size,
        return_video_metadata=True,
    )
    return images


def test_tool_returned_image_renders_vision_tokens_inside_the_tool_response(processor, page):
    messages = _conversation(_tool_message(page))

    text = processor.apply_chat_template(messages, tokenize=False, add_generation_prompt=True)

    response_block = text[text.index("<tool_response>") : text.index("</tool_response>")]
    assert response_block.count("<|vision_start|>") == 1
    assert response_block.count("<|image_pad|>") == 1
    assert "Read " in response_block and "as an image" in response_block


def test_tool_returned_image_becomes_pixel_values_and_rope_positions(processor, page):
    import torch

    from uni_agent.framework.multi_modal_postprocess import compute_multi_modal_inputs, compute_position_ids

    messages = _conversation(_tool_message(page))
    images = _extracted_images(processor, messages)
    assert images is not None and len(images) == 1

    text = processor.apply_chat_template(messages, tokenize=False, add_generation_prompt=True)
    input_ids = processor(text=[text], images=images, return_tensors="pt")["input_ids"]

    multi_modal_inputs = compute_multi_modal_inputs(processor, input_ids, {"images": images})
    assert multi_modal_inputs["pixel_values"].shape[0] == multi_modal_inputs["images_seqlens"].item()

    position_ids = compute_position_ids(processor, input_ids, torch.ones_like(input_ids), multi_modal_inputs)
    # One text row plus M-RoPE's three vision rows, over the whole rendered prompt.
    assert position_ids.shape == (1, 4, input_ids.shape[-1])


def test_default_pixel_budget_holds_a_page_to_about_1600_visual_tokens(processor, page):
    """What one look actually costs against `model.max_total_tokens`, measured not assumed."""
    images = _extracted_images(processor, _conversation(_tool_message(page)))

    assert 1400 <= _visual_tokens(processor, images) <= 1800


def test_a_small_crop_costs_far_less_than_a_page(processor, tmp_path):
    """The cheap read the budget is meant to leave room for."""
    from PIL import Image

    path = tmp_path / "crop.png"
    Image.new("RGB", (320, 240), (200, 200, 200)).save(path)
    images = _extracted_images(processor, _conversation(_tool_message(path)))

    assert _visual_tokens(processor, images) < 400
