"""Weighted tables (datatable.json "weight") — synthetic data only."""
import numpy as np
import pandas as pd
import pytest
from scipy import stats

from surveyflow.steps.table.banner_builder import BannerColumn
from surveyflow.steps.table.sig_test import welch, welch_weighted, paired, paired_weighted
from surveyflow.steps.table.table_generator import (
    WEIGHT_COL, _compute_sig_for_col, _wdesc, compute_table,
)
from surveyflow.steps.table.table_step import WeightConfigError, _attach_weight


def _col(mask, letter, sub, **kw):
    return BannerColumn(group_label="G", subgroup_label=sub, letter=letter, mask=mask, **kw)


def _cfg(**kw):
    c = {"enabled": True, "levels": [90, 95], "method": "independent"}
    c.update(kw)
    return c


META = {
    "Q1": {"label": "Q1", "answer_type": "SA", "rawdata_columns": ["Q1"],
           "choices_i18n": {"1": {"en": "Yes"}, "2": {"en": "No"}}},
    "Q5": {"label": "Q5", "answer_type": "MA", "rawdata_columns": ["Q5_1", "Q5_2"],
           "choices_i18n": {"1": {"en": "a"}, "2": {"en": "b"}}},
    "AGE": {"label": "AGE", "answer_type": "NUM", "rawdata_columns": ["AGE"],
            "choices_i18n": {}},
}


def _small():
    """4 respondents; weights 1, 3, 2, 2 (sum 8)."""
    return pd.DataFrame({
        "task_id": ["r1", "r2", "r3", "r4"],
        "g":    [1, 1, 2, 2],
        "Q1":   [1, 2, 1, np.nan],
        "Q5_1": [1, 1, 0, 0],
        "Q5_2": [1, 0, 1, 0],
        "AGE":  [20, 40, 30, 50],
        WEIGHT_COL: [1.0, 3.0, 2.0, 2.0],
    })


def _rows(block):
    return {r.label: r for r in block.rows}


# ── formulas ──────────────────────────────────────────────────────────────────

def test_unit_weights_equal_unweighted_tests():
    rng = np.random.default_rng(1)
    a, b = rng.normal(0, 1, (40, 2)), rng.normal(.5, 1.5, (60, 2))
    t0, p0 = welch(a, b)
    t1, p1 = welch_weighted(a, np.ones(40), b, np.ones(60))
    assert t1 == pytest.approx(t0) and p1 == pytest.approx(p0)
    c = a + rng.normal(.3, .4, (40, 2))
    assert paired_weighted(a, c, np.ones(40))[1] == pytest.approx(paired(a, c)[1])


def test_weight_scale_does_not_change_sig():
    rng = np.random.default_rng(2)
    a, b = rng.random((50, 1)), rng.random((70, 1)) + .2
    w1, w2 = rng.uniform(.5, 2, 50), rng.uniform(.5, 2, 70)
    assert welch_weighted(a, w1, b, w2)[1] == pytest.approx(welch_weighted(a, w1 * 7, b, w2 * 7)[1])


def test_wdesc_hand_computed():
    df = _small()
    m, sd, se = _wdesc(df.AGE, df)
    x, w, n = df.AGE.to_numpy(float), df[WEIGHT_COL].to_numpy(), 4
    mh = (w * x).sum() / w.sum()
    assert m == pytest.approx(37.5) == pytest.approx(mh)                # 300 / 8
    assert sd == pytest.approx(np.sqrt((w * (x - mh) ** 2).sum() / w.sum() * n / (n - 1)))
    assert se == pytest.approx(np.sqrt(n / (n - 1) * (w ** 2 * (x - mh) ** 2).sum()) / w.sum())
    m0, sd0, se0 = _wdesc(df.AGE, df.drop(columns=WEIGHT_COL))
    assert (m0, sd0) == pytest.approx((35.0, df.AGE.std()))            # unweighted mean


# ── compute_table ─────────────────────────────────────────────────────────────

def _run(df, stub, sig=None):
    cols = [_col(pd.Series(True, index=df.index), "", "Total", is_total=True),
            _col(df.g == 1, "A", "G1"), _col(df.g == 2, "B", "G2")]
    return compute_table([stub], cols, df, {}, sig or {"enabled": False}, q_pos_to_meta=META)


def test_sa_weighted_counts_percent_and_bases():
    rows = _rows(_run(_small(), {"question": "Q1", "stats": ["base", "percent"]})[0])
    # Q1 answered by r1 (w1), r2 (w3), r3 (w2): weighted base 6, real base 3
    assert rows["Unweighted base"].counts == {0: 3, 1: 2, 2: 1}
    assert rows["Weighted base"].row_type == "base_weighted"
    assert rows["Weighted base"].counts == {0: 6.0, 1: 4.0, 2: 2.0}
    yes = rows["Yes"]
    assert yes.counts == {0: 3.0, 1: 1.0, 2: 2.0}
    assert yes.values == pytest.approx({0: .5, 1: .25, 2: 1.0})


def test_ma_weighted_net_and_codes():
    stub = {"question": "Q5", "stats": ["base", "percent"],
            "choices": [{"codes": [1, 2], "label": "Any", "type": "combine"}]}
    rows = _rows(_run(_small(), stub)[0])
    assert rows["Weighted base"].counts[0] == 8.0
    assert rows["a"].counts[0] == 4.0                 # r1 + r2
    assert rows["Any"].counts[0] == 6.0               # r1, r2, r3 once each: 1 + 3 + 2
    assert rows["Any"].values[0] == pytest.approx(6 / 8)


def test_num_weighted_mean():
    rows = _rows(_run(_small(), {"question": "AGE", "stats": ["base", "mean"]})[0])
    assert rows["Mean"].values[0] == pytest.approx(37.5)
    assert rows["Mean"].values[1] == pytest.approx((20 * 1 + 40 * 3) / 4)


def test_unweighted_table_unchanged():
    df = _small().drop(columns=WEIGHT_COL)
    rows = _rows(_run(df, {"question": "Q1", "stats": ["base", "percent"]})[0])
    assert "Weighted base" not in rows and rows["Base"].counts == {0: 3, 1: 2, 2: 1}
    assert rows["Yes"].values[0] == pytest.approx(2 / 3)


def test_weighted_sig_uses_weights():
    """Same respondents and answers; weights flip which group is higher."""
    n = 200
    g = np.repeat([1, 2], n)
    q = np.tile(np.r_[np.ones(n // 2), np.full(n // 2, 2)], 2)
    # G1: up-weight "Yes", G2: down-weight "Yes" → weighted G1 > G2
    w = np.where((g == 1) & (q == 1), 3.0, 1.0) * np.where((g == 2) & (q == 1), 1 / 3, 1.0)
    df = pd.DataFrame({"g": g, "Q1": q})
    cols = [_col(df.g == 1, "A", "G1"), _col(df.g == 2, "B", "G2")]
    assert _compute_sig_for_col("Q1", ["1"], df, cols, _cfg())["1"] == {0: "", 1: ""}
    dfw = df.assign(**{WEIGHT_COL: w})
    assert _compute_sig_for_col("Q1", ["1"], dfw, cols, _cfg())["1"][0] == "B"


def test_unit_weights_give_same_table():
    rng = np.random.default_rng(4)
    df = pd.DataFrame({"g": rng.choice([1, 2], 300), "Q1": rng.choice([1, 2], 300).astype(float)})
    stub = {"question": "Q1", "stats": ["base", "percent"]}
    a = _rows(_run(df, stub, _cfg())[0])
    b = _rows(_run(df.assign(**{WEIGHT_COL: 1.0}), stub, _cfg())[0])
    for lbl in ("Yes", "No"):
        assert b[lbl].values == pytest.approx(a[lbl].values)
        assert b[lbl].sig_marks == a[lbl].sig_marks


# ── loading weights ───────────────────────────────────────────────────────────

def test_attach_weight_from_weights_csv(tmp_path):
    df = _small().drop(columns=WEIGHT_COL)
    pd.DataFrame({"task_id": ["r4", "r3", "r2", "r1"], "w_total": [4, 3, 2, 1]}) \
        .to_csv(tmp_path / "weights.csv", index=False)
    out = _attach_weight(df, "w_total", str(tmp_path))
    assert out[WEIGHT_COL].tolist() == [1.0, 2.0, 3.0, 4.0]
    assert WEIGHT_COL not in df.columns                      # input not mutated


def test_attach_weight_from_rawdata_column():
    df = _small().drop(columns=WEIGHT_COL).assign(wt=[1, 1, 2, 2])
    assert _attach_weight(df, "wt", None)[WEIGHT_COL].sum() == 6


def test_attach_weight_errors(tmp_path):
    df = _small().drop(columns=WEIGHT_COL)
    with pytest.raises(WeightConfigError, match="not found"):
        _attach_weight(df, "w_total", str(tmp_path))
    pd.DataFrame({"task_id": ["r1", "r2", "r3"], "w_total": [1, 1, 1]}) \
        .to_csv(tmp_path / "weights.csv", index=False)
    with pytest.raises(WeightConfigError, match="r4"):
        _attach_weight(df, "w_total", str(tmp_path))
    with pytest.raises(WeightConfigError, match="negative"):
        _attach_weight(df.assign(wt=[1, -1, 1, 1]), "wt", None)


def test_no_weight_leaves_df():
    df = _small().drop(columns=WEIGHT_COL)
    assert _attach_weight(df, None, None) is df


# ── xlsx ──────────────────────────────────────────────────────────────────────

def test_sheet_shows_weight_rows():
    from openpyxl import Workbook
    from surveyflow.steps.table.table_step import _write_sheet
    df = _small()
    cols = [_col(pd.Series(True, index=df.index), "", "Total", is_total=True),
            _col(df.g == 1, "A", "G1"), _col(df.g == 2, "B", "G2")]
    blocks = compute_table([{"question": "Q1", "stats": ["base", "percent"]}],
                           cols, df, {}, {"enabled": False}, q_pos_to_meta=META)
    wb = Workbook()
    _write_sheet(wb.active, {"title": "T", "weight": "w_total"},
                 {"sheet": "Count", "cell_content": "count"}, cols, blocks)
    cells = [c.value for row in wb.active.iter_rows() for c in row if c.value is not None]
    assert "Unweighted base" in cells and "Weighted base" in cells
    assert any(isinstance(v, str) and "Weighted by: w_total" in v for v in cells)


def test_ranking_and_custom_ref_weighted():
    df = _small().assign(R_1=[1, 2, 1, 2], R_2=[2, 1, np.nan, 1])
    meta = {**META, "RK": {"label": "RK", "answer_type": "ranking",
                           "rawdata_columns": ["R_1", "R_2"],
                           "choices_i18n": {"1": {"en": "x"}, "2": {"en": "y"}}}}
    cols = [_col(pd.Series(True, index=df.index), "", "Total", is_total=True)]
    blocks = compute_table(
        [{"question": "RK", "stats": ["base", "percent"], "ranking_mode": "rank_dist"},
         {"type": "custom_ref", "ref": "Grp", "stats": ["base", "percent"]}],
        cols, df, {}, {"enabled": False}, q_pos_to_meta=meta,
        custom_defs={"Grp": [{"label": "G1 only", "filter": {"question": "g", "codes": [1]}}]},
    )
    rank1 = _rows(blocks[0].sub_blocks[0])
    assert rank1["Weighted base"].counts[0] == 8.0
    assert rank1["x"].counts[0] == 3.0                 # r1 (1) + r3 (2)
    rank2 = _rows(blocks[0].sub_blocks[1])
    assert rank2["Unweighted base"].counts[0] == 3     # r3 did not rank 2nd
    cr = _rows(blocks[1])
    assert cr["Weighted base"].counts[0] == 8.0
    assert cr["G1 only"].values[0] == pytest.approx(4 / 8)
