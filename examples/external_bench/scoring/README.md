# Office benchmark scorers

Drivers that score rollouts produced by the `external_bench` task with each benchmark's official
code. The official checkouts are submodules,
`third_party/{SpreadsheetBench,ppteval,WordEval,OmegaUse-OfficeVal}` ([third_party/README.md](../../../third_party/README.md)),
used unmodified and never imported by the training code; each driver runs in its own conda
environment, never the training one. `summary.json` records the checkout's commit.

Input: a run directory, `.runtime/external_bench/<benchmark>/<run>/`, holding `run.json` and
`episodes/<instance>/<episode>/{episode.json, transcript.json, files/...}`. Output: that run's `score/` directory,
replaced on every scoring.

Rules every driver follows:

- The denominator is the benchmark's own task list. A crashed episode (no `episode.json`) or one
  that wrote no output scores 0 and is counted, never dropped.
- Anything that rewrites a file (recalculation, conversion) runs on a copy, so a run can be
  re-scored later against a newer scorer or another LibreOffice.
- SpreadsheetBench runs LibreOffice recalculation in the rollout image with `--network none`,
  recording its version in `score/summary.json` next to the scorer's commit. PPT-Eval's default
  `libreoffice+poppler` mode invokes host `soffice` and `pdftoppm` directly (each `soffice` call on
  an isolated profile) and records `conversion_mode`. OmegaUse-OfficeVal runs its non-COM verifiers
  on Linux and dispatches its COM-required verifiers (`core.config.COM_REQUIRED_VERIFIER_IDS`) to a
  local `dockurr/windows` (`winvm`) container over SSH + shared SMB folder (`\\host.lan\Data`) +
  `schtasks /it` (interactive desktop session), recording `com_mode` and `com_scored_ids` in
  `score/summary.json`; pass `--skip-com` to run Linux-only without `winvm`. WordEval's evaluator
  reads every prediction through desktop Word over COM, so the evaluation itself runs on a Windows
  machine, between this driver's `export` and `summarize`; `summary.json` records the Word build
  each slot's report names.

| benchmark | driver | official code used |
|---|---|---|
| SpreadsheetBench Verified | `spreadsheetbench/score.sh <run dir>` | `evaluation/open_spreadsheet.py`, `evaluation/evaluation.py:compare_workbooks` |
| PPT-Eval | `ppteval/score.sh <run dir>` (after `ppteval/setup.sh login` and `hydrate`) | `python -m ppteval.run_benchmark --verify-only`, `--conversion-mode libreoffice+poppler` (default; or `online` for PowerPoint Online) |
| WordEval | `wordeval/score.sh export <run dir>`, `wordeval/evaluate.ps1` on Windows with Word, `wordeval/score.sh summarize <run dir>` | `scripts/evaluate_wordeval.py --release-manifest version.json` (method `word_object`) |
| OmegaUse-OfficeVal | `officeval/score.sh <run dir>` (with `winvm.env` or `--winvm-*`; `--skip-com` for Linux-only) | `core.document_validator.validate_documents`, `core.worker.run_verifier` (COM off on Linux, COM on in `dockurr/windows`), the `verifiers/` |

## Data

Benchmark data lives in each official checkout, at paths its own `.gitignore` already ignores, so
no golden file enters this repository and the checkouts' `git status` stays clean:

- SpreadsheetBench: `data/spreadsheetbench_verified_400/`, extracted from the checkout's tarball.
  The one path its `.gitignore` does not cover, so extracting it also lists it in the submodule's
  own `info/exclude` (`../README.md` has the command); `.gitmodules` sets `ignore = untracked` on
  the submodule as well, so this repository's status stays clean even where that step was missed.
- PPT-Eval: `data/source_decks/` (the 12 decks of `data/files/PowerPoint/files.txt`, the input of
  `setup.sh hydrate`) and `data/files/PowerPoint/` (what hydration writes, read by the registry and
  the grader).
- WordEval: everything is in the checkout's history under `wordeval/<track>/`, the inputs in
  `inputs/`, the gold in `references/` and `oracle.jsonl`. The pool builder reads `cases.jsonl` only.
- OmegaUse-OfficeVal: no golden files; the verifiers hold what they check. The inputs are the
  Hugging Face revision the checkout's `officeval_runner/prepare_dataset.py` pins, fetched by
  `bench_pools.ipynb` into the machine's `HF_HUB_CACHE` rather than the checkout, whose `data/` is tracked.

`ppteval/secrets.env` holds credentials rather than data: it stays here, ignored by git, because
`run_benchmark` would let a `.env` in the PPT-Eval checkout override it.

## Environments

One conda environment per benchmark, built from the requirements file beside its driver. Activate
it before running that benchmark's `score.sh` or `setup.sh`; each refuses to run under any other
environment.

```bash
conda create -n bench-ssb python=3.12 -y
conda run -n bench-ssb pip install -r examples/external_bench/scoring/spreadsheetbench/requirements.txt

conda create -n bench-ppteval python=3.12 -y
conda run -n bench-ppteval pip install -r examples/external_bench/scoring/ppteval/requirements.lock.txt
conda run -n bench-ppteval python -m playwright install chromium

conda create -n bench-officeval python=3.12 -y
conda run -n bench-officeval pip install -r examples/external_bench/scoring/officeval/requirements.txt
```

- `bench-ssb`: what the official `evaluation.py` imports (openpyxl, numpy, tqdm), plus docker on
  the host.
- `bench-ppteval`: PPT-Eval's own `uv.lock`, exported to `ppteval/requirements.lock.txt`, plus host
  LibreOffice (`soffice`) and Poppler (`pdftoppm`) for default `libreoffice+poppler` scoring (and
  Playwright Chromium for `setup.sh hydrate` or `--conversion-mode online`). The package is not
  installed into it; `score.sh` runs from the checkout, so the checkout's code is what grades.
  After moving the submodule to a newer commit, export again (uv only does the export; install it
  with `pip install uv` wherever convenient) and reinstall:

  ```bash
  cd third_party/ppteval
  uv export --frozen --no-hashes --no-dev --no-emit-project \
      > ../../examples/external_bench/scoring/ppteval/requirements.lock.txt
  ```

- `bench-officeval`: the checkout's `pyproject.toml` dependencies at its own specifiers, without
  `pywin32`. The package is not installed; `score.py` imports `core` from the checkout. A few
  verifiers use `ffmpeg`/`ffprobe` or `tesseract` when they are on `PATH` and do without otherwise;
  `score/summary.json` records which were found. For full 100-task scoring (including COM-required
  verifiers), run a local `dockurr/windows` (`winvm`) container with desktop Microsoft Office,
  OpenSSH server, autologon interactive desktop session, and Windows Python with the checkout's
  dependencies including `pywin32`, configured via `officeval/winvm.env` (see
  `officeval/winvm.env.example`) or `--winvm-*` flags. Pass `--rescore-com` to re-run only the COM
  verifiers against an existing `score/` (e.g. after rearming an expired O365 Grace license via
  `OSPP.VBS /rearm`), or `--skip-com` to explicitly run Linux-only.
- WordEval has none on this side: `score.sh` needs only `python3`. The Windows machine needs
  Python 3.10+ with the checkout's `requirements.txt` (pywin32, psutil) and desktop Word.
