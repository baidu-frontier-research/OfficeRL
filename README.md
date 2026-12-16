# OfficeRL: Training Office-Editing Agents via Verified Task Synthesis

[![arXiv: 2612.13448](https://img.shields.io/badge/arXiv-2612.13448-b31b1b.svg?logo=arxiv&logoColor=white)](https://arxiv.org/abs/2612.13448)
[![License: Apache-2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](./LICENSE)
[![Model: OfficeRL-9B](https://img.shields.io/badge/Model-OfficeRL--9B-yellow.svg?logo=huggingface)](https://huggingface.co/baidu-frontier-research/OfficeRL-9B)
[![Dataset: OfficeRL-500](https://img.shields.io/badge/Dataset-OfficeRL--500-yellow.svg?logo=huggingface)](https://huggingface.co/datasets/baidu-frontier-research/OfficeRL-500)

**OfficeRL** is an open environment, deterministic scorer, verified task-synthesis pipeline, and reinforcement learning recipe for training agents that edit Excel, Word, and PowerPoint documents.

- **OfficeRL-Rules (`officerl_rules`)**: A standalone OOXML rule catalog and deterministic scorer covering **675 executable rules** across Excel, Word, and PowerPoint plus **five whole-file integrity checks** (content preservation, XML well-formedness & content types, package structure, anti-imitation, and headless LibreOffice formula recalculation).
- **Verified Task Synthesis (`taskgen.core`, `taskgen.synth_doc`, `taskgen.real_doc`)**: Dual-route synthesis supporting both **fully synthetic** initial documents (PersonaHub personas, style references, and 96 bundled native Office seeds under `taskgen/synth_doc/office_seeds/`) and **real-doc** documents fetched and filtered from Common Crawl. 
- **RL Training & Evaluation (`uni_agent`, `verl`, `examples/office_rl`, `examples/external_bench`)**: Asynchronous multi-turn ReAct RL training with **DPPO-TV** (`examples/office_rl/configs/officerl_9b_dppo_tv.yaml`) inside isolated Docker sandboxes, plus unmodified submodule evaluation harnesses for **SpreadsheetBench Verified**, **PPT-Eval**, **WordEval**, and **OmegaUse-OfficeVal**.

## Repository Layout


| Path                       | Description                                                                                                                                                                                                            |
| ---------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `officerl_rules/`          | **OfficeRL-Rules**: 675-rule deterministic OOXML scorer, ISO/IEC 29500 schemas, and 5 whole-file integrity checks.                                                                                                     |
| `taskgen/core/`            | Shared synthesis orchestration: Agent backends, reviewed rule specifications, OOXML preview helpers, deterministic rule checks, and Auditor reviews.                                                                   |
| `taskgen/synth_doc/`       | **Synthetic route** (produces `OfficeRL-500` and the 96-task validation set): style references and 96 native Office seeds (`office_seeds/`).                                                                           |
| `taskgen/real_doc/`        | **Real-doc route**: Common Crawl fetch, normalization, PII screening, qualification pipeline, and original-document preservation gates.                                                                                |
| `uni_agent/`               | `OfficeRLTask` and `ExternalBenchTask` environments, isolated sandbox reward scoring, LibreOffice recalculation, and agent gateway.                                                                                    |
| `verl/`                    | Vendored [verl](https://github.com/volcengine/verl) with DPPO-TV, per-turn verifiable penalties, trainable-token-weighted group baseline, and async warmup extensions.                                                 |
| `examples/office_rl/`      | Sandbox `Dockerfile`, task config, Ray `runtime_env.yaml`, launch/inference scripts (`submit.sh`, `eval_checkpoint.sh`, `eval_endpoint.sh`, `parallel_infer_api.py`), and the reported paper configs (`configs/`).     |
| `examples/external_bench/` | Rollout and official-submodule scoring drivers for external Office benchmarks.                                                                                                                                         |
| `tests/`                   | Unit tests for `officerl_rules`, task synthesis (`tests/taskgen`), RL runtime (`tests/uni_agent`), and verl extensions (`tests/verl`).                                                                                 |
| `third_party/`             | Official external benchmark repositories pinned unmodified as git submodules.                                                                                                                                          |

## Quickstart

### 1. Build the Office Sandbox Image

```bash
docker build \
  --platform linux/amd64 \
  -t officerl-sandbox:v1-lo26.2.4.2 \
  examples/office_rl

docker run --rm --platform linux/amd64 officerl-sandbox:v1-lo26.2.4.2 verify-office-image
```

### 2. Download External Data & Model Assets (Hugging Face)

Large datasets, model weights, and PersonaHub personas are hosted outside Git:

- **OfficeRL-500** (`officerl_500.parquet`, 525 synthetic training tasks) and **OfficeRL-Val-96** (`officerl_val_96.parquet`, 96 held-out synthetic validation tasks): [baidu-frontier-research/OfficeRL-500](https://huggingface.co/datasets/baidu-frontier-research/OfficeRL-500):

```bash
hf download baidu-frontier-research/OfficeRL-500 \
  --repo-type dataset \
  --include "*.parquet" \
  --local-dir data
```

- **OfficeRL-9B** weights: [baidu-frontier-research/OfficeRL-9B](https://huggingface.co/baidu-frontier-research/OfficeRL-9B) (fine-tuned from [`Qwen/Qwen3.5-9B`](https://huggingface.co/Qwen/Qwen3.5-9B)).
- **PersonaHub personas** (`taskgen/synth_doc/personas.jsonl`, required only when running `taskgen.synth_doc`):

```bash
hf download proj-persona/PersonaHub persona.jsonl \
  --repo-type dataset \
  --local-dir taskgen/synth_doc
mv taskgen/synth_doc/persona.jsonl taskgen/synth_doc/personas.jsonl
```

### 3. Synthesize Verified Tasks

Copy the provider config template and configure your model endpoint:

```bash
cp taskgen/core/config.example.json taskgen/core/config.json
```

Run the **synthetic route** (`taskgen.synth_doc`, after downloading `personas.jsonl`) or the **real-doc route** (`taskgen.real_doc`):

```bash
# Synthetic route (OfficeRL-500 recipe)
taskgen/synth_doc/generate_pool_tasks.sh --dry-run
taskgen/synth_doc/generate_pool_tasks.sh

# Real-doc route (fetch & qualify Common Crawl documents, then generate)
python -m taskgen.real_doc.fetch_real_docs --help
taskgen/real_doc/generate_pool_tasks.sh --dry-run
```

Convert a synthesis run directory into a training/validation Parquet pool:

```bash
python -m uni_agent.tasks.office_rl.preprocess \
  --generation-root .runtime/taskgen/<run_dir> \
  --output data/officerl_500.parquet
```

### 4. Train & Evaluate OfficeRL-9B

Place `officerl_500.parquet` and `officerl_val_96.parquet` under `data/`, ensure a local Docker daemon holds `officerl-sandbox:v1-lo26.2.4.2`, and launch from the repository root:

```bash
# Reported DPPO-TV training run (2 epochs, 32 steps)
examples/office_rl/submit.sh officerl_9b_dppo_tv

# Held-out validation evaluation (officerl_9b_eval.yaml)
examples/office_rl/eval_checkpoint.sh <checkpoint_or_hf_id>
```

### 5. Evaluate on External Benchmarks

Initialize submodules and follow [examples/external_bench/README.md](examples/external_bench/README.md):

```bash
git submodule update --init --recursive
examples/external_bench/eval_bench.sh spreadsheetbench <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
examples/external_bench/eval_bench.sh ppteval <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
examples/external_bench/eval_bench.sh wordeval <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
examples/external_bench/eval_bench.sh officeval <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
```

## Licensing, Data Provenance & Takedown

- **Codebase, `officerl_rules`, synthesis pipelines, and Docker sandbox**: Released under the [Apache-2.0 License](./LICENSE).
- **Datasets (`OfficeRL-500`, `OfficeRL-Val-96`)**: Released under **CC BY 4.0**. Both released task sets are fully synthetic; no third-party user documents, crawled templates, or Common Crawl files are redistributed.
- **Model weights (`OfficeRL-9B`)**: Subject to the base **Qwen3.5-9B** license.
- **Third-party assets**: External benchmarks under `third_party/` are pinned as unmodified git submodules under their own licenses (see [third_party/README.md](third_party/README.md)) and are not redistributed here. Persona prompts come from [PersonaHub](https://huggingface.co/datasets/proj-persona/PersonaHub); OOXML validation schemas under `officerl_rules/schemas/` follow ISO/IEC 29500-4.
- **Takedown requests**: If you believe any released asset infringes copyright or raises privacy concerns, please open an issue on this repository or contact the corresponding authors listed in the paper for prompt review and removal.

## Acknowledgements

Built on top of [verl](https://github.com/volcengine/verl) and [Uni-Agent](https://github.com/verl-project/uni-agent).
