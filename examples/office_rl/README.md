# OfficeRL Training & Sandbox Runtime

This directory contains the Docker sandbox, task configuration, launch scripts, and DPPO-TV training configs for **OfficeRL** (`OfficeRLTask -> ReActAgent -> DockerSandbox -> TaskResult`).
Only the initial document $d_0$ is mounted in the sandbox; initial-document bytes and `officerl_rules` rules remain on the host worker, and offline gold documents never enter training Parquet pools or containers.

## Build the sandbox image

The image is intentionally an Office execution environment rather than an Agent
distribution. It contains:

- Python 3.12 with pinned `openpyxl`, `XlsxWriter`, `python-docx`, `python-pptx`,
  `lxml`, `Pillow`, and `pypdf` versions.
- LibreOffice 26.2.4.2 plus `zip`/`unzip`, `xmllint`, `qpdf`, `pdfinfo`, and
  `pdftoppm` for structural and rendered-output checks.
- The system `python3` can `import uno`: a `.pth` puts LibreOffice's
  bundled pyuno on the path and sets `URE_BOOTSTRAP`/`UNO_PATH`, so a script can drive a
  `soffice --headless --accept=...` instance through the UNO API (pivot tables, slide
  transitions, fields). `officehelper.bootstrap()` does not work here: it starts soffice
  without `--headless`, and there is no display.
- Bash, tmux, `find`, `grep`, `rg`, `file`, `jq`, and `tree` for persistent shell
  work and file discovery.
- English and Simplified Chinese Tesseract data, plus Noto CJK, Noto Core,
  Liberation, Carlito, Caladea, and DejaVu fonts.

ReAct itself runs on the Uni-Agent worker, so no Agent CLI, model client, Node.js,
browser, or desktop UI is installed inside the image. No episode should install
packages or rely on container network access.

Build the `linux/amd64` image for local Docker execution:

```bash
LOCAL_IMAGE=officerl-sandbox:v1-lo26.2.4.2

docker buildx build \
  --builder default \
  --pull=false \
  --platform linux/amd64 \
  --load \
  -t "$LOCAL_IMAGE" \
  examples/office_rl

docker image inspect "$LOCAL_IMAGE" --format '{{.Os}}/{{.Architecture}}'
docker run --rm --platform linux/amd64 "$LOCAL_IMAGE" verify-office-image
```

The expected architecture is `linux/amd64`. The build itself runs
`verify-office-image`; the explicit post-build invocation checks the loaded image.
The verifier creates DOCX/XLSX/PPTX files, validates their OOXML ZIP containers,
renders them to PDF with LibreOffice, parses and rasterizes the PDFs, and checks
OCR availability. It does not validate a particular benchmark task.

## ReAct Office Agent

`task_config_docker.yaml` selects the generic ReAct loop and exposes five tools:

- `Bash` runs the installed Python Office libraries, search tools, OOXML/PDF
  utilities, OCR, and LibreOffice CLI operations in a persistent shell.
- `Read`, `Write`, and `Edit` inspect or modify helper scripts and other text files.
  Binary Office documents still go through `Bash` and format-specific libraries.
- `submit` ends the episode after the target Office file has been saved in place.

The model endpoint is called by ReAct on the host through the OpenAI-compatible
chat-completions protocol. The host decodes the packed Office file from the
dataset row and copies it into the sandbox. Neither operation requires
container network access.

### Local Docker

`task_config_docker.yaml` uses the locally loaded image, refuses registry pulls, and
disables container networking. It requires a running Docker Desktop
or another compatible local Docker daemon.

A sandbox's resource ceiling -- 4GiB of memory, 2 cores, 128 processes -- is the
`--memory` / `--cpus` / `--pids-limit` in that file's `run_args`, enforced by the daemon's
own cgroups. Make sure each trainer node has a running local Docker daemon with the sandbox image loaded.

These flags reach the work because the work is the daemon's child. Every call -- the Bash
tool's commands, `read`, `write`, `edit`, and both directions of file transfer -- goes down
the stdin of a `docker exec -i ... bash` opened once per sandbox, so it runs under the
container's cgroup, its capabilities, its seccomp profile and its rlimits without the
trainer arranging any of it. Measured through a session against this config: `CapEff
00000000a80425fb`, `Seccomp 2`, `memory.max` 4GiB, `pids.max` 128, `ulimit -f` 128MiB. It is
also what makes a tool call cheap: 0.08ms against 69.8ms for one `docker exec` per call, and
the Bash tool's tmux fallback used seven of those per call.

The `--ulimit` caps (`fsize`, `core`) are setrlimit rather than cgroup, and they reach the
session for the same reason -- it is a process dockerd started.

`docker cp` is not used in either direction: it costs a daemon round trip per call and
resolves its path on the host side of the rootfs, which is the wrong place for anything the
container mounted over. A write is a base64 heredoc down the session, a read is `base64`
over it.

## Build Parquet

```bash
python -m uni_agent.tasks.office_rl.preprocess \
  --generation-root .runtime/taskgen/rl_200x4_20260915-2043
```

The default output is `.runtime/taskgen/rl_200x4_20260915-2043.parquet`. Pass `--output`
to write somewhere else. Preprocessing converts every JSON under `generated_tasks/`
and packs the non-empty local files declared by each task's `config[type=download]`
entries into the row. A configured filename is matched case-insensitively against
the local instance directory and uploaded using the configured spelling, matching
the source dataset's Windows filesystem semantics. Empty placeholders are omitted.

The prompt lists the uploaded files and identifies `/workspace/<target_name>`
separately. The target may be one of the uploaded files or may need to be created by
the agent. File bytes and scorer JSON remain hidden Task metadata; gold documents must
not be published in Parquet or copied into the image.

## What is in this directory

Launching a run is a shell script; choosing data is a notebook. The logic the notebook calls lives
in `uni_agent/tasks/office_rl/pool.py` and is tested there, so a notebook cell holds parameters and
the tables a decision is read off.

| | Files | What it does |
|---|---|---|
| **Launch** | `submit.sh` | submits any config under `configs/`: training or evaluation |
| | `eval_checkpoint.sh`, `eval_endpoint.sh` | scores a checkpoint, or a model someone else serves |
| | `cleanup_sandboxes.sh` | removes this trainer's leftover sandbox containers |
| **Data** | `pool.ipynb` | builds a task pool from generation runs; cuts eval slices; audits a pool |
| **Image** | `Dockerfile`, `requirements.txt`, `verify_office_image.py` | the sandbox image and its check |
| **Support** | `configs/`, `task_config_docker.yaml`, `runtime_env.yaml` | run configs, shared task base, Ray runtime env |

The notebooks need a kernel with this project's dependencies -- `python -m pip install ipykernel`
into the training environment, not the system `jupyter`, which runs a different interpreter. Each
`chdir`s to the repository root, so every path in it is repo-relative, as in the configs.

The generator and the RL runtime must share the same `officerl_rules` revision.
`pool.ipynb` leaves out a task naming a rule the scorer cannot
evaluate, since such a task fails for every rollout while keeping its weight in the denominator.

## Inference and training

For a single local Docker debug episode, use low concurrency and an
OpenAI-compatible policy endpoint reachable from the Mac or Linux host:

```bash
BASE_URL=http://gateway-host:8000/v1 \
MODEL=baidu-frontier-research/OfficeRL-9B \
python examples/office_rl/parallel_infer_api.py \
  --data-path data/officerl_val_96.parquet \
  --task-config examples/office_rl/task_config_docker.yaml \
  --limit 1 \
  --n 1 \
  --concurrency 1
```

To launch the reported **OfficeRL-9B** DPPO-TV training run from the repository root:

```bash
examples/office_rl/submit.sh officerl_9b_dppo_tv
```

Reward is the terminal `[0, 1]` score returned by `officerl_rules.osworld_metric.score_office_rules`
(enforcing all five whole-file integrity checks: content preservation, XML well-formedness & content types,
package structure, anti-imitation, and headless LibreOffice recalculation for computed-value rules),
minus the per-turn environment issue penalties configured in `_train_base.yaml`.
