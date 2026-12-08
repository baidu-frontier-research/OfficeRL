from __future__ import annotations

from types import SimpleNamespace

import torch

from tests.uni_agent.support import FakeProcessor


def test_compute_multi_modal_inputs_returns_empty_dict_without_processor():
    """Without a processor, multimodal postprocess is a no-op and returns an
    empty field map even when raw image data is present."""
    from uni_agent.framework.multi_modal_postprocess import compute_multi_modal_inputs

    input_ids = torch.tensor([[1, 2, 3]], dtype=torch.long)

    assert compute_multi_modal_inputs(None, input_ids, {"images": ["image://a.png"]}) == {}


def test_compute_multi_modal_inputs_returns_image_tensors_and_images_seqlens():
    """Image inputs are converted through the processor while generated
    ``input_ids`` and ``attention_mask`` are stripped from the TQ payload."""
    from uni_agent.framework.multi_modal_postprocess import compute_multi_modal_inputs

    processor = FakeProcessor()
    input_ids = torch.tensor([[11, processor.image_token_id, 12]], dtype=torch.long)

    multi_modal_inputs = compute_multi_modal_inputs(
        processor,
        input_ids,
        {"images": ["image://a.png"]},
    )

    assert "input_ids" not in multi_modal_inputs
    assert "attention_mask" not in multi_modal_inputs
    assert tuple(multi_modal_inputs["pixel_values"].shape) == (1, 3, 2, 2)
    assert multi_modal_inputs["image_grid_thw"].tolist() == [[1, 2, 3]]
    assert multi_modal_inputs["images_seqlens"].tolist() == [6]
    assert "mm_token_type_ids" in multi_modal_inputs


def test_compute_position_ids_keeps_the_mrope_layout_for_a_text_only_sample():
    """The row count follows the processor, not the sample: under an M-RoPE processor
    a sample that read no image still gets the four rows, without a RoPE call."""
    from uni_agent.framework.multi_modal_postprocess import compute_position_ids

    processor = FakeProcessor()
    input_ids = torch.tensor([[7, 8, 9, 10]], dtype=torch.long)
    attention_mask = torch.tensor([[0, 1, 1, 1]], dtype=torch.long)

    position_ids = compute_position_ids(processor, input_ids, attention_mask, {})

    assert tuple(position_ids.shape) == (1, 4, 4)
    # With no vision span, t/h/w advance with the text position.
    assert position_ids[0].tolist() == [[1, 0, 1, 2]] * 4
    assert processor.last_get_rope_index_call is None


def test_compute_position_ids_stays_flat_without_an_mrope_processor():
    """A model on plain 1D RoPE keeps the flat layout. VERL binds `get_rope_index`
    onto M-RoPE processors only, so its absence is what the layout keys off."""
    from uni_agent.framework.multi_modal_postprocess import compute_position_ids

    input_ids = torch.tensor([[7, 8, 9, 10]], dtype=torch.long)
    attention_mask = torch.tensor([[0, 1, 1, 1]], dtype=torch.long)

    for processor in (None, SimpleNamespace()):
        position_ids = compute_position_ids(processor, input_ids, attention_mask, {})

        assert tuple(position_ids.shape) == (1, 4)
        assert position_ids.tolist() == [[0, 0, 1, 2]]


def test_position_ids_of_an_image_and_a_text_sample_pack_into_one_column():
    """The shape that broke: when only some episodes of a rollout read an image, their
    position ids still share an ndim, so TransferQueue can pack the column instead of
    degrading it to a NonTensorStack and stranding the error a whole rollout later."""
    from uni_agent.framework.multi_modal_postprocess import compute_position_ids

    processor = FakeProcessor()
    with_image = torch.tensor([[11, processor.image_token_id, 12, 13, 14]], dtype=torch.long)
    text_only = torch.tensor([[11, 12, 13, 14]], dtype=torch.long)
    rows = [
        compute_position_ids(
            processor,
            with_image,
            torch.ones_like(with_image),
            {
                "image_grid_thw": torch.tensor([[1, 2, 3]], dtype=torch.long),
                "mm_token_type_ids": torch.ones_like(with_image),
            },
        ).squeeze(0),
        compute_position_ids(processor, text_only, torch.ones_like(text_only), {}).squeeze(0),
    ]

    packed = torch.nested.as_nested_tensor(rows, layout=torch.strided)

    assert [tuple(row.shape) for row in packed.unbind()] == [(4, 5), (4, 4)]


def test_compute_position_ids_returns_multimodal_shape_with_processor():
    """With multimodal processor outputs, position ids combine the text row
    with the processor-provided vision RoPE rows."""
    from uni_agent.framework.multi_modal_postprocess import compute_position_ids

    processor = FakeProcessor()
    input_ids = torch.tensor(
        [[11, processor.image_token_id, processor.video_token_id, 12]],
        dtype=torch.long,
    )
    attention_mask = torch.ones_like(input_ids)
    multi_modal_inputs = {
        "image_grid_thw": torch.tensor([[1, 2, 3]], dtype=torch.long),
        "video_grid_thw": torch.tensor([[1, 3, 4]], dtype=torch.long),
        "mm_token_type_ids": torch.ones_like(input_ids),
    }

    position_ids = compute_position_ids(processor, input_ids, attention_mask, multi_modal_inputs)

    assert tuple(position_ids.shape) == (1, 4, 4)
    assert position_ids[0, 0].tolist() == [0, 1, 2, 3]
    assert processor.last_get_rope_index_call["mm_token_type_ids"].tolist() == [[0, 1, 2, 0]]
