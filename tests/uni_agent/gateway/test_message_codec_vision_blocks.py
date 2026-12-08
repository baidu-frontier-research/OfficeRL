"""Both image-block shapes reach the vision extractor as something it can read."""

from __future__ import annotations

import base64
import io

import pytest

from uni_agent.gateway.session.codec import flatten_vision_url_blocks


def _data_url() -> str:
    from PIL import Image

    buffer = io.BytesIO()
    Image.new("RGB", (128, 128), (200, 30, 30)).save(buffer, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buffer.getvalue()).decode()


def test_nested_openai_image_url_is_flattened():
    url = "data:image/png;base64,AAAA"
    content = [{"type": "text", "text": "x"}, {"type": "image_url", "image_url": {"url": url}}]
    messages = [{"role": "tool", "content": content}]

    flattened = flatten_vision_url_blocks(messages)

    assert flattened[0]["content"][1] == {"type": "image_url", "image_url": url}
    # The caller's message is session state and must not be rewritten under it.
    assert messages[0]["content"][1]["image_url"] == {"url": url}


def test_messages_needing_no_rewrite_are_passed_through_by_identity():
    messages = [
        {"role": "user", "content": "plain string"},
        {"role": "tool", "content": [{"type": "image_url", "image_url": "data:image/png;base64,AAAA"}]},
    ]

    flattened = flatten_vision_url_blocks(messages)

    assert flattened[0] is messages[0]
    assert flattened[1] is messages[1]


@pytest.mark.parametrize("nested", [True, False])
def test_both_shapes_survive_the_real_qwen_extractor(nested):
    process_vision_info = pytest.importorskip("qwen_vl_utils").process_vision_info
    url = _data_url()
    block = {"type": "image_url", "image_url": {"url": url} if nested else url}
    messages = [{"role": "tool", "content": [{"type": "text", "text": "look"}, block]}]

    images, _videos = process_vision_info(
        flatten_vision_url_blocks(messages),
        image_patch_size=16,
        return_video_metadata=True,
    )

    assert images is not None and len(images) == 1
    assert images[0].size == (128, 128)  # inside qwen_vl_utils' min/max pixel band, so no resize
