# Copyright 2026 Bytedance Ltd. and/or its affiliates
#
# Licensed under the Apache License, Version 2.0 (the "License");
# you may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#
#     http://www.apache.org/licenses/LICENSE-2.0
#
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.

"""CPU tests for fused-MoE handling in ``verl/utils/vllm/vllm_quant_utils.py``.

Current vLLM builds construct a ``MoERunner`` and keep fused expert weights on
its ``RoutedExperts`` child (``experts`` -> ``experts.routed_experts``). These
tests exercise that module layout with lightweight fakes (no real vLLM needed).
"""

import importlib.util
import sys
import types
from pathlib import Path

import torch

_REPO_ROOT = Path(__file__).resolve().parents[2]
_VLLM_UTILS_DIR = _REPO_ROOT / "verl/utils/vllm"
_MODULE_PATH = _VLLM_UTILS_DIR / "vllm_quant_utils.py"


def _make_module(name: str) -> types.ModuleType:
    return types.ModuleType(name)


def _load_quant_utils():
    """Load ``vllm_quant_utils`` with heavyweight dependencies stubbed."""

    class _FakeLinearBase(torch.nn.Module):
        def __init__(self, dtype=torch.float8_e4m3fn):
            super().__init__()
            self.weight = torch.empty(2, 2, dtype=dtype)

    ns: dict = {"LinearBase": _FakeLinearBase}

    fused_moe_pkg = _make_module("vllm.model_executor.layers.fused_moe")
    linear_mod = _make_module("vllm.model_executor.layers.linear")
    linear_mod.LinearBase = _FakeLinearBase

    class _FakeRoutedExperts(torch.nn.Module):
        def __init__(self, dtype=torch.float8_e4m3fn):
            super().__init__()
            self.w13_weight = torch.empty(2, 2, dtype=dtype)
            self.w2_weight = torch.empty(2, 2, dtype=dtype)

    class _FakeMoERunner(torch.nn.Module):
        def __init__(self, dtype=torch.float8_e4m3fn):
            super().__init__()
            self.routed_experts = _FakeRoutedExperts(dtype)

    fused_moe_pkg.RoutedExperts = _FakeRoutedExperts
    fused_moe_pkg.MoERunner = _FakeMoERunner
    ns.update(RoutedExperts=_FakeRoutedExperts, MoERunner=_FakeMoERunner)

    # verl leaf modules that pull in torch/triton or vLLM at import time.
    fake_kernel = _make_module("verl.utils.kernel.fp8_kernel")
    fake_kernel.scaled_fp8_blockwise = lambda *a, **k: (None, None)

    # The vllm_fp8_utils / vllm_fp4_utils siblings only touch vLLM inside
    # function bodies, so they can be imported for real. Stub the package
    # ``__init__`` (which does pull heavyweight deps) but point its search path
    # at the real directory so the submodule imports still resolve.
    fake_vllm_pkg = _make_module("verl.utils.vllm")
    fake_vllm_pkg.__path__ = [str(_VLLM_UTILS_DIR)]

    fakes = {
        "vllm": _make_module("vllm"),
        "vllm.model_executor": _make_module("vllm.model_executor"),
        "vllm.model_executor.layers": _make_module("vllm.model_executor.layers"),
        "vllm.model_executor.layers.fused_moe": fused_moe_pkg,
        "vllm.model_executor.layers.linear": linear_mod,
        "verl.utils.kernel": _make_module("verl.utils.kernel"),
        "verl.utils.kernel.fp8_kernel": fake_kernel,
        "verl.utils.vllm": fake_vllm_pkg,
    }

    saved = {name: sys.modules.get(name) for name in fakes}
    preexisting = set(sys.modules)
    try:
        sys.modules.update(fakes)
        spec = importlib.util.spec_from_file_location("verl_vllm_quant_utils_under_test", _MODULE_PATH)
        module = importlib.util.module_from_spec(spec)
        assert spec is not None and spec.loader is not None
        spec.loader.exec_module(module)
    finally:
        # The sibling modules imported above are bound to the stubbed package,
        # so drop them rather than leave them for the next importer.
        for name in set(sys.modules) - preexisting:
            if name.startswith("verl.utils.vllm."):
                sys.modules.pop(name, None)
        for name, prev in saved.items():
            if prev is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = prev
    return module, ns


PACKED_MODULES_MAPPING = {
    "qkv_proj": ["q_proj", "k_proj", "v_proj"],
    "gate_up_proj": ["gate_proj", "up_proj"],
}


def _build_model(ns: dict, moe_dtype=torch.float8_e4m3fn):
    """Build ``model.layers.0`` with an attention linear and a fused-MoE block."""
    linear_cls = ns["LinearBase"]
    moe_cls = ns["MoERunner"]

    attn = torch.nn.Module()
    attn.qkv_proj = linear_cls(torch.float8_e4m3fn)

    mlp = torch.nn.Module()
    mlp.experts = moe_cls(moe_dtype)
    mlp.gate = linear_cls(torch.bfloat16)  # router: must NOT be treated as fp8

    layer0 = torch.nn.Module()
    layer0.self_attn = attn
    layer0.mlp = mlp

    inner = torch.nn.Module()
    inner.layers = torch.nn.ModuleList([layer0])

    model = torch.nn.Module()
    model.model = inner
    model.packed_modules_mapping = PACKED_MODULES_MAPPING
    return model


def test_vllm_resolves_routed_experts_and_does_not_crash():
    """Per-expert names must resolve to the ``RoutedExperts`` weight holder."""
    mod, ns = _load_quant_utils()
    model = _build_model(ns)

    routed_experts = model.model.layers[0].mlp.experts.routed_experts
    assert isinstance(routed_experts, ns["RoutedExperts"])

    # Class resolution landed on the concrete post-refactor classes.
    assert ns["RoutedExperts"] in mod._EXPERT_WEIGHT_CLASSES
    assert ns["MoERunner"] in mod._MOE_STOP_CLASSES

    # The exact name that crashed before the fix: a per-expert HF weight that
    # walks into the fused-MoE block (index + proj remapped to gate_up_proj).
    name = "model.layers.0.mlp.experts.0.gate_proj.weight"
    resolved = mod.get_module_from_param_name(model, name)
    assert resolved is routed_experts

    # Already-fused expert weight name resolves to the same holder.
    resolved_fused = mod.get_module_from_param_name(model, "model.layers.0.mlp.experts.w13_weight")
    assert resolved_fused is routed_experts


def test_vllm_is_fp8_weight_detects_moe_and_linear():
    mod, ns = _load_quant_utils()
    model = _build_model(ns, moe_dtype=torch.float8_e4m3fn)

    mod.fp8_state.seen_params.clear()
    mod.fp8_state.fp8_param_names.clear()

    # fp8 expert weight (per-expert HF name) -> detected as fp8
    assert mod.is_fp8_weight("model.layers.0.mlp.experts.0.gate_proj.weight", model) is True
    # fp8 attention linear -> detected as fp8
    assert mod.is_fp8_weight("model.layers.0.self_attn.q_proj.weight", model) is True
    # bf16 router gate -> NOT fp8
    assert mod.is_fp8_weight("model.layers.0.mlp.gate.weight", model) is False


def test_vllm_bf16_experts_not_flagged_fp8():
    mod, ns = _load_quant_utils()
    model = _build_model(ns, moe_dtype=torch.bfloat16)

    mod.fp8_state.seen_params.clear()
    mod.fp8_state.fp8_param_names.clear()

    assert mod.is_fp8_weight("model.layers.0.mlp.experts.0.gate_proj.weight", model) is False
