# OfficeRL Training & Evaluation Configs

This directory contains the Hydra configurations for the reported **OfficeRL-9B** training and evaluation runs (`examples/office_rl/submit.sh <config>`). Every runnable config sets `trainer.experiment_name` equal to its filename stem.

| File | Role | Launch command |
| --- | --- | --- |
| `_train_base.yaml` | Shared base infrastructure (model `Qwen/Qwen3.5-9B`, Megatron-LM + vLLM async rollout, `OfficeRL-500` / `OfficeRL-Val-96` paths, per-turn penalties, zero-variance group filtering). Not runnable directly. | Inherited by `officerl_9b_dppo_tv.yaml` |
| `officerl_9b_dppo_tv.yaml` | **Reported paper run**: 2 epochs (32 steps, 32 tasks/step × 8 rollouts) with DPPO-TV ($\delta_{\text{low}}=\delta_{\text{high}}=0.15$, $C=10^4$), trainable-token-weighted group baseline, no KL/entropy term, fixed $L_{\max}$ token-sum normalization. | `examples/office_rl/submit.sh officerl_9b_dppo_tv` |
| `officerl_9b_eval.yaml` | Held-out validation evaluation (`val_only: true`, `officerl_val_96.parquet`, same sandbox/tools/sampling as training). | `examples/office_rl/eval_checkpoint.sh <checkpoint>` |
| `officerl_9b_external_bench_eval.yaml` | External benchmark rollout config composing `officerl_9b_eval` with the `external_bench` task (saves edited files for offline official evaluation). | `examples/external_bench/eval_bench.sh <bench> <checkpoint>` |

Trailing arguments passed to `submit.sh`, `eval_checkpoint.sh`, or `eval_bench.sh` are forwarded as Hydra overrides (for example `trainer.nnodes=1`, `actor_rollout_ref.rollout.val_kwargs.n=1`, or `data.train_files=...`).
