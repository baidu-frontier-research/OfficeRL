from __future__ import annotations

from typing import Any

import torch

from verl.utils.model import compute_position_id_with_mask

# Behavior mirrors legacy `_compute_multi_modal_inputs` / `_compute_position_ids`
# in `verl/experimental/agent_loop/agent_loop.py`.


def _split_videos_and_metadata(videos: list[Any] | None) -> tuple[list[Any] | None, list[Any] | None]:
    if not videos:
        return videos, None

    first_video = videos[0]
    if isinstance(first_video, tuple) and len(first_video) == 2:
        split_videos, video_metadata = zip(*videos, strict=False)
        return list(split_videos), list(video_metadata)

    return list(videos), None


def _to_plain_tensor_dict(processor_output) -> dict[str, torch.Tensor]:
    if hasattr(processor_output, "convert_to_tensors"):
        processor_output = processor_output.convert_to_tensors("pt")
    return dict(processor_output)


def compute_multi_modal_inputs(
    processor,
    input_ids: torch.Tensor,
    multi_modal_data: dict[str, Any] | None,
) -> dict[str, torch.Tensor]:
    """Return processor-produced multimodal tensors for a single sample."""
    if processor is None or not multi_modal_data:
        return {}

    images = multi_modal_data.get("images")
    videos, video_metadata = _split_videos_and_metadata(multi_modal_data.get("videos"))
    current_text = processor.tokenizer.decode(input_ids.squeeze(0), skip_special_tokens=True)
    multi_modal_inputs = _to_plain_tensor_dict(
        processor(
            text=[current_text],
            images=images,
            videos=videos,
            video_metadata=video_metadata,
            return_tensors="pt",
            do_sample_frames=False,
        )
    )
    multi_modal_inputs.pop("input_ids", None)
    multi_modal_inputs.pop("attention_mask", None)

    image_grid_thw = multi_modal_inputs.get("image_grid_thw")
    if image_grid_thw is not None:
        images_seqlens = torch.repeat_interleave(image_grid_thw[:, 1] * image_grid_thw[:, 2], image_grid_thw[:, 0])
        multi_modal_inputs["images_seqlens"] = images_seqlens
    return multi_modal_inputs


# M-RoPE position ids are one text row plus the vision (t, h, w) rows. Three vision
# rows holds for every processor `verl.utils.tokenizer.hf_processor` binds
# `get_rope_index` onto, and verl's engines unpad 3D position ids to exactly this
# many rows (`verl/workers/engine/fsdp/transformer_impl.py`).
_MROPE_VISION_ROWS = 3


def _uses_mrope(processor) -> bool:
    """Whether this processor's model consumes 3D (M-RoPE) position ids.

    `verl.utils.tokenizer.hf_processor` binds `get_rope_index` onto exactly the
    processors whose models want them; 1D-RoPE multimodal models (Gemma4, Mllama)
    get no such attribute and keep the flat text layout.
    """
    return processor is not None and hasattr(processor, "get_rope_index")


def _text_position_ids(input_ids: torch.Tensor, attention_mask: torch.Tensor) -> torch.Tensor:
    """The text M-RoPE row for a single sample: (1, 1, seq)."""
    valid_mask = attention_mask[0].bool()
    text_position_ids = torch.ones((1, input_ids.shape[1]), dtype=torch.long, device=input_ids.device)
    text_position_ids[0, valid_mask] = torch.arange(valid_mask.sum().item(), device=input_ids.device)
    return text_position_ids.unsqueeze(0)


def compute_position_ids(
    processor,
    input_ids: torch.Tensor,
    attention_mask: torch.Tensor,
    multi_modal_inputs: dict[str, torch.Tensor],
) -> torch.Tensor:
    """Return position ids for a single sample.

    The row count is a property of the *processor*, not of this sample: under an
    M-RoPE processor every sample gets `(1, 4, seq)` whether or not it happens to
    carry an image, so a batch's `position_ids` have a constant ndim. Branching per
    sample instead used to mix `(1, seq)` and `(1, 4, seq)` rows in one batch as soon
    as a tool could return an image, which TransferQueue's storage manager downgraded
    to a `NonTensorStack` column -- it logs the failed jagged and strided packing at
    WARNING and falls through -- and the trainer then died on `position_ids.dim()` a
    whole rollout later.
    """
    if not _uses_mrope(processor):
        return compute_position_id_with_mask(attention_mask)

    text_position_ids = _text_position_ids(input_ids, attention_mask)

    if not multi_modal_inputs:
        # No vision span, so t, h and w all advance with the text position -- the same
        # rows `get_rope_index` returns for a sequence whose tokens are all text.
        vision_position_ids = text_position_ids.expand(-1, _MROPE_VISION_ROWS, -1)
        return torch.cat((text_position_ids, vision_position_ids), dim=1)

    multi_modal_kwargs = {
        "image_grid_thw": multi_modal_inputs.get("image_grid_thw"),
        "video_grid_thw": multi_modal_inputs.get("video_grid_thw"),
    }
    if multi_modal_inputs.get("mm_token_type_ids") is not None:
        mm_token_type_ids = torch.zeros_like(input_ids)
        mm_token_type_ids[0][input_ids[0] == processor.image_token_id] = 1
        mm_token_type_ids[0][input_ids[0] == processor.video_token_id] = 2
        multi_modal_kwargs["mm_token_type_ids"] = mm_token_type_ids

    vision_position_ids, _ = processor.get_rope_index(
        input_ids=input_ids,
        attention_mask=attention_mask,
        **multi_modal_kwargs,
    )
    vision_position_ids = vision_position_ids.transpose(0, 1)

    return torch.cat((text_position_ids, vision_position_ids), dim=1)
