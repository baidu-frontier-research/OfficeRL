# External office benchmarks

The office_rl agent and its checkpoints, rolled out on benchmarks this project did not write and
scored by those benchmarks' own code. The two halves share nothing but a directory:

```
rollout                                              scoring, with each benchmark's official checkout
───────                                              ────────────────────────────────────────────────
bench_pools.ipynb      builds data/external_bench_*.parquet (inputs only, no golden files)
eval_bench.sh          rolls it out  ──►  .runtime/external_bench/<benchmark>/<run>/  ──►  scorer driver
                                          run.json                                     (scoring/)
                                          episodes/<instance>/<episode>/                 │
                                            episode.json, transcript.json,               ▼
                                            files/<sandbox paths>
                                          score/  ◄──────────────────────────────  written by the scorer
```

`<run>` is the policy and a timestamp, `<policy>_<YYYYmmdd_HHMMSS>` (e.g.
`Qwen3.5-9B_20261010_102929`), so a listing reads as which policy ran when.

- **Rollout** is the `external_bench` task (`uni_agent/tasks/external_bench/`): seed the inputs, run the
  agent with the `office_rl` image, tools, budgets and system prompt, read the declared outputs
  back. It returns no reward, so the trainer's `val-core/.../reward` for these passes is 0 and
  means nothing. Beside the outputs it keeps `transcript.json`, every message the agent exchanged
  with the model, tool calls and observations included, as sent.
- **Budgets** are the training agent's 150 steps, except where the task config's `agent_budgets`
  gives a benchmark its official harness's: OfficeVal 200 steps, PPT-Eval no step cap and 1800 s
  of wall clock. Each `episode.json` records its `budget` and `termination_reason`; one without a
  `budget` ran at 150 steps, so it is no baseline for a pass on the official budget.
- **Scoring** is `scoring/<benchmark>/score.sh` ([scoring/README.md](scoring/README.md)), with each
  benchmark's code used as shipped from its official checkout, pinned as a submodule under
  [`third_party/`](../../third_party/README.md). It runs in a conda environment of its
  own, never inside the training environment, and adds no dependency to it.
- **No golden file enters this repo** — not the pool, the task or the image; they stay in the
  official checkouts — so a benchmark here cannot become a training reward by accident.

## SpreadsheetBench (Verified)

```bash
# once: extract the data inside the official checkout, and have the checkout ignore it (its own
# .gitignore does not cover it, and the official files stay unmodified)
tar -xzf third_party/SpreadsheetBench/data/spreadsheetbench_verified_400.tar.gz \
    -C third_party/SpreadsheetBench/data
echo /data/spreadsheetbench_verified_400/ \
    >> "$(git -C third_party/SpreadsheetBench rev-parse --absolute-git-dir)/info/exclude"
# 1. bench_pools.ipynb, SpreadsheetBench section  ->  data/external_bench_spreadsheetbench_verified.parquet
# 2. roll out (extra arguments are Hydra overrides, e.g. more rollouts per task)
examples/external_bench/eval_bench.sh spreadsheetbench <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
# 3. score
conda activate bench-ssb
examples/external_bench/scoring/spreadsheetbench/score.sh .runtime/external_bench/spreadsheetbench/<run>
```

Read `score/summary.json`. It carries four figures: golden files as shipped vs recalculated, each
over all 400 tasks and over the official set (`exclude`-flagged tasks left out). It also lists the
tasks no output can change: goldens that fail against themselves, and initial files that already
pass. Report which figure you quote.

## PPT-Eval

Scoring renders slides locally with LibreOffice and Poppler (`--conversion-mode libreoffice+poppler`
by default: `soffice` to PDF, then `pdftoppm` to images, without OneDrive) and grades them with a
judge model, so scoring needs host `soffice`/`pdftoppm` and an Anthropic key (`ANTHROPIC_API_KEY`).
One-time input hydration still uses PowerPoint Online, so initial setup also needs a Microsoft
account with OneDrive (`CLIENT_ID`):

```bash
cd examples/external_bench/scoring/ppteval
conda activate bench-ppteval
cp secrets.env.example secrets.env   # CLIENT_ID (for hydration / online mode, see checkout's SETUP.md), ANTHROPIC_API_KEY
./setup.sh login                     # device-code login: open the printed URL, enter the code
./setup.sh hydrate                   # writes the PowerPoint-Online copies of the 12 decks into the checkout
./setup.sh check
```

Then, per checkpoint:

```bash
# 1. bench_pools.ipynb, PPT-Eval section  ->  data/external_bench_ppteval.parquet
#    (only after hydration: the pool references the hydrated decks and records their digests)
# 2. roll out
examples/external_bench/eval_bench.sh ppteval <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
# 3. score (renders locally via libreoffice+poppler by default;
#    pass --conversion-mode online to render through PowerPoint Online instead)
conda activate bench-ppteval
examples/external_bench/scoring/ppteval/score.sh .runtime/external_bench/ppteval/<run>
```

The episode sees the workspace PPT-Eval's own CLI agents see (`TASK.md`, `OUTPUT_INSTRUCTIONS.md`,
`inputs/`, `output/` under `/workspace`) and the same one-line prompt. Read `score/summary.json`:
PPT-Eval's own `avg_score` / `success_rate` per rollout slot, their mean over slots, `conversion_mode`,
and `ungraded`, the tasks that scored 0 because grading itself failed. By default, `score.sh` renders
decks locally with `--conversion-mode libreoffice+poppler` (each `soffice` call uses an isolated
profile so concurrent workers do not collide) without contacting OneDrive. Passing
`--conversion-mode online` instead renders through PowerPoint Online (matching how the hydrated
originals' slide images were rendered) and caches exported zips by deck digest in
`.runtime/external_bench/ppteval/.render_cache/`, shared by all runs, so a deck already rendered
(an unchanged input, a retried or regraded task) is not sent to PowerPoint Online again.
Re-hydrating changes the decks, so build the pool again afterwards; the task and the scorer both
refuse an episode whose deck digest no longer matches.

## OmegaUse-OfficeVal

Non-COM verifiers run in parallel on Linux; the COM-required verifiers
(`core.config.COM_REQUIRED_VERIFIER_IDS`, 9 tasks at the pinned submodule revision) run sequentially
inside a local `dockurr/windows` (`winvm`) container with desktop Microsoft Office installed,
dispatched over SSH via `schtasks /it` into the container's autologon interactive desktop session.
This matches the paper's full 100-task scoring protocol.

```bash
# once: configure your local dockurr/windows (winvm) shared folder and SSH settings
cp examples/external_bench/scoring/officeval/winvm.env.example \
   examples/external_bench/scoring/officeval/winvm.env
# edit winvm.env with OFFICEVAL_WINVM_SHARED and OFFICEVAL_WINVM_SSH_KEY

# 1. bench_pools.ipynb, OfficeVal section  ->  data/external_bench_officeval.parquet
#    (fetches the pinned dataset once into `HF_HUB_CACHE`, which the pool references)
# 2. roll out
examples/external_bench/eval_bench.sh officeval <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
# 3. score (all 100 tasks: Linux non-COM + winvm COM; use --rescore-com to re-run COM only,
#    or --skip-com to explicitly skip COM verifiers on Linux without winvm)
conda activate bench-officeval
examples/external_bench/scoring/officeval/score.sh .runtime/external_bench/officeval/<run>
```

The episode sees what OfficeVal's Codex runner gives its agent: the task's input files in an
otherwise empty `/workspace` and the runner's prompt around the Chinese instruction. The
deliverables have no fixed names, so what is read back is every Office file under `/workspace` that
the agent created or touched, with the time it last wrote it. Read `score/summary.json`: the
official completion rate per rollout slot and across slots, also by operation intent and domain,
`dim1_pass` (the share that passed the usability gate), `com_mode`, and `com_scored_ids`. With
default `winvm` scoring, `skipped` is empty and `scorable` equals `all` (all 100 tasks); when run
with `--skip-com`, the COM-required tasks are listed under `skipped`, excluded from `scorable`, and
counted as 0 in `all`. `sanity` is what the untouched inputs score when submitted as deliverables,
the floor an agent that re-saves its inputs unchanged reaches; read the completion against it.

## WordEval

WordEval's evaluator reads each prediction through desktop Microsoft Word over COM, so it runs
only on Windows with Word installed and activated, in an interactive session. Rollout and the
bookkeeping around scoring stay here; the evaluation itself runs on that machine.

```bash
# 1. bench_pools.ipynb, WordEval section  ->  data/external_bench_wordeval.parquet
# 2. roll out
examples/external_bench/eval_bench.sh wordeval <checkpoint> actor_rollout_ref.rollout.val_kwargs.n=1
# 3a. export the predictions in the evaluator's layout, one tree per rollout slot
examples/external_bench/scoring/wordeval/score.sh export .runtime/external_bench/wordeval/<run>
# 3b. on Windows: a WordEval checkout at the commit 3a printed, `pip install -r requirements.txt`,
#     score/predictions/ copied over, then
#       .\evaluate.ps1 -WordEval C:\src\WordEval -Predictions C:\scratch\<run>\predictions
#     and copy the results\ it writes next to predictions\ back to <run>/score/results/
# 3c. summarize
examples/external_bench/scoring/wordeval/score.sh summarize .runtime/external_bench/wordeval/<run>
```

The episode sees the case folder WordEval's own exporter (`scripts/export_wordeval_inputs.py`)
writes, at `/workspace`: `input.docx` and `instruction.txt`, with the instruction as the user
message and one line saying to save the result as `/workspace/pred.docx`. The pool holds all 642
cases, 546 atomic and 96 compositional. WordEval declares no agent budget, so the episode runs on
the training agent's 150 steps. `evaluate.ps1` runs `scripts/evaluate_wordeval.py` once per slot
with `--release-manifest version.json`, sequentially, with the default isolated workers and 180 s
per case. `summarize` refuses a report whose release manifest was not verified, whose oracles are
not this checkout's, or that saw a prediction other than the one exported. Read
`score/summary.json`: the official `pass_rate` (passes over all 642 cases, a missing prediction
counting as a fail) per slot, per track, the group macro over `source_command`, their mean over
slots, and `by_behavior`. `infra_gate_exceeded` marks a slot where Word errors exceeded the
evaluator's 1% gate; rerun that slot. Word's build, fonts and language can change results, so
compare checkpoints scored on one machine.

## Comparing checkpoints

One benchmark, one pool, one system prompt, one agent config for every checkpoint compared. A
benchmark-specific hint in the prompt makes a different agent; if you want to measure one, run it
as its own labelled variant.
