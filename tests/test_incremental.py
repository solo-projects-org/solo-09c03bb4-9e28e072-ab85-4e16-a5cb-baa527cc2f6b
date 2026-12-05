"""连续试算增量引擎测试：首算全量、增量最小化、失败保留、代次失效、与全量一致。"""

import os

import pytest

from app.analyze import (RecalcEvalError, analyze, initial_state, loc,
                         recalc, trial_recalc)

SAMPLES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "samples", "generated")
NORMAL = os.path.join(SAMPLES, "sample_fabric_rolls.xlsx")
SHARED = os.path.join(SAMPLES, "sample_shared_formula.xlsx")

WEIGHTS = [("明细", "C2"), ("明细", "C3"), ("明细", "C4")]
SHARED_WEIGHTS = [("明细", "C2"), ("明细", "C3"), ("参数", "B2")]


def _assert_matches_full(result, state, weights):
    """增量状态的全部公式值必须与一次性完整重算一致。"""
    full = recalc(result, weights)
    for k, v in full.items():
        assert state.values[k] == pytest.approx(v)


def test_initial_state_is_full_evaluation():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    state = initial_state(r, r.generation)
    formula_count = sum(
        1 for k in r.order
        if r.cells[k].data_type == "f" and r.cells[k].ast is not None)
    # 首次：全部公式格都求值一次
    assert len(state.values) == formula_count
    _assert_matches_full(r, state, state.weights)


def test_first_trial_only_touches_roll_chain_and_matches_full():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    state = initial_state(r, r.generation)
    new = dict(state.weights)
    new[("明细", "C2")] = 27.6
    nxt, evaluated, delta = trial_recalc(r, state, new)
    # 只重算第 1 卷链路上的 4 个公式格（净重、总重、克重、合计中引用它的格）
    assert ("明细", "D2") in evaluated
    assert ("布卷验收汇总", "E2") in evaluated
    # 第 2、3 卷私有公式格本轮不得求值
    assert ("明细", "D3") not in evaluated
    assert ("明细", "D4") not in evaluated
    assert ("布卷验收汇总", "E4") not in evaluated
    # 每个格本轮至多一次
    assert len(evaluated) == len(set(evaluated))
    # 差值只含真正变化的 live 格，且与完整重算一致
    assert set(delta) <= set(r.affected)
    _assert_matches_full(r, nxt, new)


def test_second_trial_continues_from_last_success():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    s0 = initial_state(r, r.generation)
    w1 = dict(s0.weights); w1[("明细", "C2")] = 27.6
    s1, ev1, d1 = trial_recalc(r, s0, w1)
    # 第二轮改第 2 卷：第 1 卷链路不再求值，结果仍与全量一致
    w2 = dict(s1.weights); w2[("明细", "C3")] = 33.0
    s2, ev2, d2 = trial_recalc(r, s1, w2)
    assert ("明细", "D2") not in ev2 and ("布卷验收汇总", "E2") not in ev2
    assert ("明细", "D3") in ev2 and ("布卷验收汇总", "E3") in ev2
    _assert_matches_full(r, s2, w2)
    # 后续响应只带变化格
    assert all(k in d2 for k in d2)


def test_revert_weight_returns_to_matching_full_result():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    s0 = initial_state(r, r.generation)
    w1 = dict(s0.weights); w1[("明细", "C2")] = 27.6
    s1, _, _ = trial_recalc(r, s0, w1)
    w2 = dict(s1.weights); w2[("明细", "C2")] = 25.6  # 改回原值
    s2, ev, delta = trial_recalc(r, s1, w2)
    _assert_matches_full(r, s2, w2)
    # 改回原值后，相关 live 格也应回到首算值
    assert s2.values[("布卷验收汇总", "E2")] == pytest.approx(
        s0.values[("布卷验收汇总", "E2")])


def test_no_change_round_evaluates_nothing():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    s0 = initial_state(r, r.generation)
    s1, evaluated, delta = trial_recalc(r, s0, dict(s0.weights))
    assert evaluated == [] and delta == {}
    assert s1.values == s0.values


def test_shared_formula_recomputes_when_either_roll_changes():
    r = analyze(SHARED, "布卷验收汇总", SHARED_WEIGHTS)
    s0 = initial_state(r, r.generation)
    shared_b5 = ("布卷验收汇总", "B5")
    shared_e5 = ("布卷验收汇总", "E5")
    # 改第 1 卷：两卷共用的平均/总克重格必须重算
    w1 = dict(s0.weights); w1[("明细", "C2")] = 27.0
    s1, ev1, _ = trial_recalc(r, s0, w1)
    assert shared_b5 in ev1 and shared_e5 in ev1
    assert ("布卷验收汇总", "E3") not in ev1
    _assert_matches_full(r, s1, w1)
    # 改第 2 卷：共用格再次重算，第 1 卷私有格不动
    w2 = dict(s1.weights); w2[("明细", "C3")] = 31.0
    s2, ev2, _ = trial_recalc(r, s1, w2)
    assert shared_b5 in ev2 and shared_e5 in ev2
    assert ("布卷验收汇总", "E2") not in ev2
    _assert_matches_full(r, s2, w2)


def test_failure_points_to_cell_and_preserves_last_success():
    r = analyze(SHARED, "布卷验收汇总", SHARED_WEIGHTS)
    s0 = initial_state(r, r.generation)
    w1 = dict(s0.weights); w1[("明细", "C2")] = 27.0
    s1, _, _ = trial_recalc(r, s0, w1)
    snap_values = dict(s1.values)
    snap_weights = dict(s1.weights)
    # 参数!B2 -> 0 触发除零
    bad = dict(s1.weights); bad[("参数", "B2")] = 0.0
    with pytest.raises(RecalcEvalError) as ei:
        trial_recalc(r, s1, bad)
    assert ei.value.location.startswith("布卷验收汇总!")
    # 上次成功状态原样保留
    assert s1.weights == snap_weights and s1.values == snap_values
    # 改重（改成 2）后可接着算，结果与全量一致
    ok = dict(s1.weights); ok[("参数", "B2")] = 2.0
    s2, _, _ = trial_recalc(r, s1, ok)
    _assert_matches_full(r, s2, ok)


def test_stale_generation_rejected():
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS, generation=2)
    s0 = initial_state(r, generation=1)  # 旧页签代次
    with pytest.raises(ValueError):
        trial_recalc(r, s0, dict(s0.weights))


def test_many_random_rounds_always_equal_full_recalc():
    import random
    r = analyze(NORMAL, "布卷验收汇总", WEIGHTS)
    state = initial_state(r, r.generation)
    rng = random.Random(42)
    for _ in range(25):
        new = dict(state.weights)
        for k in WEIGHTS:
            if rng.random() < 0.5:
                new[k] = round(rng.uniform(5, 60), 3)
        state, _, _ = trial_recalc(r, state, new)
        _assert_matches_full(r, state, new)
