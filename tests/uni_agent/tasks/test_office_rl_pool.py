"""Task pools built from generation runs: one row per task, the unevaluable left out."""

from __future__ import annotations

import collections
import json
import random
from pathlib import Path

import pytest

from uni_agent.tasks.office_rl import pool

ARM = "examples/office_rl/configs/_train_base.yaml"
EVAL = "examples/office_rl/configs/officerl_9b_eval.yaml"


def _scoring_task(goals, rule="r", *, legacy=False):
    rule_id = (lambda g: f"goal:intent-{g}/assertion:1") if legacy else (lambda g: f"goal-{g}/rule:1")
    groups = [
        {
            "full_score": 1.0,
            "logic": "AND",
            "rules": [{"id": rule_id(g), "name": rule, "params": {}}],
        }
        for g in range(1, goals + 1)
    ]
    return json.dumps({"rules": {"Word": {"groups": groups}}, "target_files": {"Word": {"name": "t.docx"}}})


def _pool_rows(goals, count, *, rule="r", app="Word", prefix=""):
    return [
        {
            "prompt": [{"role": "user", "content": "do it"}],
            "extra_info": {
                "tools_kwargs": {
                    "task": {
                        "prompt": [{"role": "user", "content": "do it"}],
                        "metadata": {
                            "instance_id": f"{prefix}{app}-{rule}-{goals}-{i}",
                            "app": app,
                            "officerl_rules_task_json": _scoring_task(goals, rule=rule).replace('"Word"', f'"{app}"'),
                        },
                    }
                }
            },
        }
        for i in range(count)
    ]


def test_the_goal_count_is_the_distinct_goals_a_task_is_scored_on():
    assert pool.goal_count({"app": "Word", "officerl_rules_task_json": _scoring_task(6)}) == 6
    assert pool.goal_count({"app": "Word", "officerl_rules_task_json": _scoring_task(6, legacy=True)}) == 6
    assert pool.goal_count({"app": "Word"}) == 0


def test_an_arm_is_repointed_at_its_training_pool_and_keeps_its_eval_pool(tmp_path):
    config = tmp_path / "arm.yaml"
    config.write_text(Path(ARM).read_text())
    before = [line for line in config.read_text().splitlines() if "val_files:" in line]

    pool.point_config(config, pool.REPO_ROOT / "data" / "rl_12_2-4goal_20260101.parquet")

    text = config.read_text()
    assert text.count("${oc.env:REPO_ROOT}/data/rl_12_2-4goal_20260101.parquet") == 1
    assert [line for line in text.splitlines() if "val_files:" in line] == before


def test_a_val_only_config_is_repointed_on_both_keys(tmp_path):
    config = tmp_path / "eval.yaml"
    config.write_text(Path(EVAL).read_text())

    pool.point_config(
        config, pool.REPO_ROOT / "data" / "eval_12_2goal_20260101.parquet", keys=("val_files", "train_files")
    )

    assert config.read_text().count("${oc.env:REPO_ROOT}/data/eval_12_2goal_20260101.parquet") == 2


def test_a_pool_is_one_row_per_task_capped_by_goal_count():
    rows, layout = pool.select({2: _pool_rows(2, 3), 6: _pool_rows(6, 3)}, tasks={6: 2})

    ids = [pool.task_metadata(row)["instance_id"] for row in rows]
    assert len(ids) == len(set(ids)) == 3 + 2
    assert layout == {2: {"available": 3, "tasks": 3}, 6: {"available": 3, "tasks": 2}}
    assert pool.select({4: _pool_rows(4, 2)}, tasks={4: 0})[0] == []


def test_an_eval_slice_shares_no_task_with_the_pool_cut_from_the_rest():
    held, rest = pool.hold_out({2: _pool_rows(2, 5)}, {2: 2})

    held_ids = {pool.task_metadata(row)["instance_id"] for row in held[2]}
    rest_ids = {pool.task_metadata(row)["instance_id"] for row in rest[2]}
    assert len(held_ids) == 2 and len(rest_ids) == 3 and not held_ids & rest_ids


def test_a_task_the_scorer_cannot_evaluate_is_left_out(monkeypatch):
    import uni_agent.tasks.office_rl.preprocess as preprocess

    roots = {"good": _pool_rows(2, 2), "bad": [{**row} for row in _pool_rows(4, 1, rule="no_such_rule")]}
    monkeypatch.setattr(preprocess, "build_rows", lambda root: roots[str(root)])
    monkeypatch.setattr(
        pool,
        "unevaluable_groups",
        lambda metadata: (1, int("no_such_rule" in metadata["officerl_rules_task_json"])),
    )

    by_level, report = pool.load_tasks(["good", "bad", "good"])

    assert {level: len(rows) for level, rows in by_level.items()} == {2: 2}
    assert report[2]["duplicate"] == 2 and report[4]["unevaluable rule"] == 1


def test_a_pool_outside_data_is_refused(tmp_path):
    config = tmp_path / "arm.yaml"
    config.write_text(Path(ARM).read_text())

    with pytest.raises(ValueError):
        pool.point_config(config, tmp_path / "elsewhere.parquet")


def test_single_goal_tasks_are_picked_in_proportion_to_their_rule_groups():
    rows = _pool_rows(1, 50, rule="font") + _pool_rows(1, 50, rule="table") + _pool_rows(1, 50, rule="chart")
    group_of = {"font": "word/text", "table": "word/table", "chart": "word/chart"}
    shares = {"Word": {"word/text": 0.6, "word/table": 0.3, "word/chart": 0.1}}

    rows_out, layout = pool.select_by_app({1: rows}, {("Word", 1): 20}, shares=shares, group_of=group_of)

    picked = collections.Counter(pool.rule_names(pool.task_metadata(row))[0] for row in rows_out)
    assert picked == {"font": 12, "table": 6, "chart": 2}
    assert layout == {"Word/1": {"available": 150, "wanted": 20, "tasks": 20}}


def test_a_group_short_of_tasks_passes_its_share_to_the_others():
    rows = _pool_rows(1, 2, rule="font") + _pool_rows(1, 50, rule="table")
    group_of = {"font": "word/text", "table": "word/table"}

    picked = pool.pick_by_share(rows, 10, {"word/text": 0.5, "word/table": 0.5}, group_of, rng=random.Random(0))

    assert collections.Counter(pool.rule_names(pool.task_metadata(row))[0] for row in picked) == {"font": 2, "table": 8}


def test_a_goal_binding_its_rule_twice_is_picked_in_that_rules_group():
    rows = _pool_rows(1, 3, rule="font")
    task = json.loads(_scoring_task(1, rule="font"))
    group = task["rules"]["Word"]["groups"][0]
    group["rules"].append(dict(group["rules"][0], id="goal-1/rule:2"))
    rows[0]["extra_info"]["tools_kwargs"]["task"]["metadata"]["officerl_rules_task_json"] = json.dumps(task)

    picked = pool.pick_by_share(rows, 3, {"word/text": 1.0}, {"font": "word/text"}, rng=random.Random(0))

    assert len(picked) == 3


def test_quotas_are_per_app_and_goal_count():
    by_level = {1: _pool_rows(1, 5, app="Excel"), 4: _pool_rows(4, 5, app="Excel") + _pool_rows(4, 5, app="PPT")}

    rows, layout = pool.select_by_app(by_level, {("Excel", 4): 3, ("PPT", 4): 5})

    apps = collections.Counter((pool.task_metadata(row)["app"], pool.goal_count(pool.task_metadata(row))) for row in rows)
    assert apps == {("Excel", 4): 3, ("PPT", 4): 5}
    assert "Excel/1" not in layout
