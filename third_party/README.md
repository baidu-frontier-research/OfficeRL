# Third-party benchmark checkouts

The official code of the four external office benchmarks reported in the paper, pinned as git
submodules and used unmodified by `examples/external_bench/` (the pool builder `bench_pools.ipynb`
and the scorers under `scoring/`). Nothing in the training code imports them.

| submodule | upstream | license |
|---|---|---|
| `SpreadsheetBench` | https://github.com/RUCKBReasoning/SpreadsheetBench | CC BY-SA 4.0 |
| `ppteval` | https://github.com/microsoft/ppteval | MIT |
| `WordEval` | https://github.com/microsoft/WordEval | MIT (data under `wordeval/`: CDLA-Permissive-2.0) |
| `OmegaUse-OfficeVal` | https://github.com/baidu-frontier-research/OmegaUse-OfficeVal | Apache-2.0 |

```bash
git submodule update --init third_party/        # check them out at the pinned commits
```

A scorer records `git rev-parse HEAD` of the checkout it graded with in `score/summary.json`, so
moving a pin is a deliberate commit here (`git -C third_party/<name> checkout <commit>`, then
`git add third_party/<name>`), and runs scored before and after it say which they used.

## Data

Except for `WordEval`, the benchmark data is not in these repositories' history. It lives inside
each checkout at a path that checkout ignores (or in `HF_HUB_CACHE`), and has to be put there once
per clone of this repository; the `examples/external_bench/` READMEs say how for each benchmark:

- `SpreadsheetBench/data/spreadsheetbench_verified_400/`: extracted from the checkout's own tarball,
  and listed in the submodule's `info/exclude`, since the checkout's `.gitignore` does not cover it.
- `ppteval/data/source_decks/` and the hydrated `ppteval/data/files/PowerPoint/`: `scoring/ppteval/setup.sh hydrate`.
- `WordEval`: none; `wordeval/` (inputs, references, oracles, 26 MB) is in the checkout's history.
- `OmegaUse-OfficeVal`: none in the checkout; `bench_pools.ipynb` fetches its dataset into the Hugging Face hub cache.

Pools reference their inputs under `third_party/` by repository-relative path, resolved against
`REPO_ROOT` when an episode starts, so a pool built on one machine runs on another that keeps the
repository elsewhere, provided the data is there too. Ray never packages this directory
(`runtime_env.yaml` excludes it); every node reads it from the repository itself.
