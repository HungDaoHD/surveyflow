"""Unit tests for the column sig-test engine (synthetic data only)."""
import numpy as np
import pandas as pd
import pytest
from scipy import stats

from surveyflow.steps.table.banner_builder import BannerColumn
from surveyflow.steps.table.sig_test import (
    SigConfigError, SigOptions, adjust_pvalues, paired, run_sig,
    validate_sheet_sig, welch, indicator_sampler,
)
from surveyflow.steps.table.table_generator import (
    _compute_sig_for_col, _compute_sig_group, _compute_sig_mean,
    _compute_sig_paired_mode,
)
from surveyflow.steps.table.table_step import _sig_config_from_tables


# ── helpers ───────────────────────────────────────────────────────────────────

def _col(mask, letter, sub, group="G", **kw):
    return BannerColumn(group_label=group, subgroup_label=sub, letter=letter,
                        mask=mask, **kw)


def _cfg(**kw):
    base = {"enabled": True, "levels": [90, 95], "method": "independent"}
    base.update(kw)
    return base


@pytest.fixture
def df():
    """400 respondents: gender 1/2 (200 each), Q1 SA codes 1-5.
    Men pick code 1 far more often; 40 women did not answer Q1."""
    rng = np.random.default_rng(7)
    gender = np.repeat([1, 2], 200)
    q1 = np.where(gender == 1,
                  rng.choice([1, 2, 3, 4, 5], 400, p=[.6, .1, .1, .1, .1]),
                  rng.choice([1, 2, 3, 4, 5], 400, p=[.2, .2, .2, .2, .2])).astype(float)
    q1[200:240] = np.nan
    score = rng.normal(np.where(gender == 1, 4.0, 3.0), 1.0)
    return pd.DataFrame({"gender": gender, "Q1": q1, "score": score})


# ── statistics ────────────────────────────────────────────────────────────────

def test_welch_matches_scipy():
    rng = np.random.default_rng(1)
    a, b = rng.normal(0, 1, 50), rng.normal(.4, 2, 70)
    t, p = welch(a[:, None], b[:, None])
    ref = stats.ttest_ind(a, b, equal_var=False)
    assert t[0] == pytest.approx(ref.statistic)
    assert p[0] == pytest.approx(ref.pvalue)


def test_paired_matches_scipy():
    rng = np.random.default_rng(2)
    a = rng.normal(0, 1, 40)
    b = a + rng.normal(.3, .5, 40)
    t, p = paired(a[:, None], b[:, None])
    ref = stats.ttest_rel(a, b)
    assert t[0] == pytest.approx(ref.statistic)
    assert p[0] == pytest.approx(ref.pvalue)


@pytest.mark.parametrize("method,expected", [
    ("bonferroni", [0.04, 0.16, 0.12, 0.8]),
    ("holm",       [0.04, 0.09, 0.09, 0.2]),
    ("fdr_bh",     [0.04, 0.16 / 3, 0.16 / 3, 0.2]),
])
def test_adjust_pvalues_hand_computed(method, expected):
    p = np.array([0.01, 0.04, 0.03, 0.2])
    assert adjust_pvalues(p, method) == pytest.approx(expected)


@pytest.mark.parametrize("method", ["bonferroni", "holm", "fdr_bh"])
def test_adjust_pvalues_matches_statsmodels(method):
    sm = pytest.importorskip("statsmodels.stats.multitest")
    p = np.random.default_rng(3).uniform(0, .2, 12)
    assert adjust_pvalues(p, method) == pytest.approx(sm.multipletests(p, method=method)[1])


def test_adjust_none_is_identity():
    p = np.array([0.2, 0.01])
    assert adjust_pvalues(p, None) == pytest.approx(p)


# ── engine ────────────────────────────────────────────────────────────────────

def test_basic_letters_and_answerer_base(df):
    cols = [_col(df.gender == 1, "A", "Male"), _col(df.gender == 2, "B", "Female")]
    marks = _compute_sig_for_col("Q1", ["1", "2"], df, cols, _cfg())
    assert marks["1"] == {0: "B", 1: ""}           # men higher on code 1
    assert marks["2"][1] in ("A", "a", "")          # women not lower on code 2

    # p-value uses only respondents who answered Q1 (160 women, not 200)
    men = (df.Q1[df.gender == 1] == 1).astype(float).to_numpy()
    women = (df.Q1[(df.gender == 2) & df.Q1.notna()] == 1).astype(float).to_numpy()
    sampler = indicator_sampler(df.Q1, [{1.0}])
    _, arr, w = sampler(1, df.gender == 2)
    assert w is None
    assert len(arr) == len(women) == 160
    _, p = welch(men[:, None], women[:, None])
    assert p[0] < 0.05


def test_min_base_skips_small_columns(df):
    small = df.iloc[list(range(0, 20)) + list(range(240, 260))]
    cols = [_col(small.gender == 1, "A", "Male"), _col(small.gender == 2, "B", "Female")]
    assert _compute_sig_for_col("Q1", ["1"], small, cols, _cfg())["1"] == {0: "", 1: ""}
    marks = _compute_sig_for_col("Q1", ["1"], small, cols, _cfg(min_base=10))["1"]
    assert marks[0] != "" or marks[1] != ""


def test_sig_pairs_limits_comparisons(df):
    third = pd.Series(np.arange(len(df)) % 2 == 0, index=df.index)
    cols = [_col(df.gender == 1, "A", "Male"), _col(df.gender == 2, "B", "Female"),
            _col(third, "C", "Even")]
    marks = _compute_sig_for_col("Q1", ["1"], df, cols, _cfg(sig_pairs=[["B", "C"]]))["1"]
    assert "B" not in marks[0].upper() and "A" not in marks[1].upper()
    assert "C" not in marks[0].upper()


def test_total_vs_rest_equals_rest_comparison(df):
    total = df.Q1.notna()
    cols = [_col(total, "A", "Total", is_group_total=True),
            _col(df.gender == 1, "B", "Male"), _col(df.gender == 2, "C", "Female")]
    marks = _compute_sig_for_col("Q1", ["1"], df, cols, _cfg(sig_total="vs_rest"))["1"]
    # Total minus Male == Female → Total vs Male behaves like Female vs Male
    assert marks[1].count("A") + marks[1].count("a") == 1     # Male beats "rest of total"
    assert "C" in marks[1]

    none = _compute_sig_for_col("Q1", ["1"], df, cols, _cfg(sig_total="none"))["1"]
    assert none[0] == "" and "A" not in none[1].upper()


def test_global_total_never_tested(df):
    cols = [_col(pd.Series(True, index=df.index), "", "Total", is_total=True),
            _col(df.gender == 1, "A", "Male"), _col(df.gender == 2, "B", "Female")]
    marks = _compute_sig_for_col("Q1", ["1"], df, cols, _cfg())["1"]
    assert marks[0] == ""


def test_p_adjust_only_removes_marks(df):
    third = pd.Series(np.arange(len(df)) % 3 == 0, index=df.index)
    cols = [_col(df.gender == 1, "A", "Male"), _col(df.gender == 2, "B", "Female"),
            _col(third, "C", "Third")]
    raw = _compute_sig_for_col("Q1", ["1", "3"], df, cols, _cfg())
    adj = _compute_sig_for_col("Q1", ["1", "3"], df, cols, _cfg(p_adjust="bonferroni"))
    for code in raw:
        for i in raw[code]:
            assert set(adj[code][i].upper()) <= set(raw[code][i].upper())


def test_group_and_mean_rows(df):
    cols = [_col(df.gender == 1, "A", "Male"), _col(df.gender == 2, "B", "Female")]
    assert _compute_sig_group("Q1", ["1", "2"], df, cols, _cfg())[0] == "B"
    assert _compute_sig_mean(df.score, cols, _cfg())[0] == "B"


def test_disabled_returns_empty(df):
    cols = [_col(df.gender == 1, "A", "Male"), _col(df.gender == 2, "B", "Female")]
    assert _compute_sig_for_col("Q1", ["1"], df, cols, {"enabled": False})["1"] == {0: "", 1: ""}


def test_paired_mode_related_uses_paired_test():
    rng = np.random.default_rng(5)
    n = 120
    b1 = rng.choice([1, 2], n, p=[.7, .3]).astype(float)
    b2 = np.where(rng.random(n) < .8, b1, 2.0)        # brand 2 = brand 1 but shifted to code 2
    b2[:10] = np.nan                                    # 10 did not rate brand 2
    df = pd.DataFrame({"Q_r1": b1, "Q_r2": b2})
    all_ = pd.Series(True, index=df.index)
    cols = [_col(all_, "A", "Brand 1", matrix_row_code="1"),
            _col(all_, "B", "Brand 2", matrix_row_code="2")]
    marks = _compute_sig_paired_mode(["1"], cols, df, lambda bc: f"Q_r{bc.matrix_row_code}",
                                     _cfg(method="related"))["1"]
    assert marks[0] == "B"
    keep = ~np.isnan(b2)
    ref = stats.ttest_rel((b1[keep] == 1).astype(float), (b2[keep] == 1).astype(float))
    assert ref.pvalue < .05


# ── config validation ─────────────────────────────────────────────────────────

def _sheet(**kw):
    s = {"sheet": "Sig", "cell_content": "percentage", "show_sig": True,
         "levels": [90, 95], "enabled": True}
    s.update(kw)
    return s


def test_related_rejected_outside_paired_mode():
    with pytest.raises(SigConfigError, match="related"):
        _sig_config_from_tables({"tables": [_sheet(method="related")]})
    cfg = _sig_config_from_tables({"tables": [_sheet(method="related")],
                                   "banner_matrix": {"question": "Q17"}})
    assert cfg["method"] == "related"


@pytest.mark.parametrize("bad", [
    {"levels": [99]}, {"min_base": 1}, {"p_adjust": "sidak"},
    {"sig_total": "yes"}, {"sig_pairs": [["A"]]}, {"sig_pairs": [["a", "b"]]},
])
def test_invalid_options_raise(bad):
    with pytest.raises(SigConfigError):
        validate_sheet_sig(_sheet(**bad), paired_mode_available=False)


def test_config_defaults_and_union():
    cfg = _sig_config_from_tables({"tables": [
        _sheet(levels=[95]), _sheet(sheet="Sig90", levels=[90]),
        {"sheet": "Pct", "show_sig": False},
    ]})
    assert cfg == {"enabled": True, "levels": [90, 95], "method": "independent",
                   "min_base": 30, "sig_pairs": None, "p_adjust": None,
                   "sig_total": "vs_rest"}
    assert _sig_config_from_tables({"tables": [{"sheet": "Pct"}]})["enabled"] is False


def test_options_parsing():
    o = SigOptions.from_config(_cfg(sig_pairs=[["a", "B"]], levels=[95]))
    assert o.sig_pairs == [("A", "B")] and o.alpha_low is None and o.alpha_high == .05


# ── MA net count (union, not sum) ─────────────────────────────────────────────

def _ma_fixture():
    """6 respondents, MA Q5 codes 1-3 as binary columns; resp 5 not shown Q5."""
    df = pd.DataFrame({
        "g":    [1, 1, 1, 2, 2, 2],
        "Q5_1": [1, 1, 0, 1, 0, np.nan],
        "Q5_2": [1, 0, 0, 1, 1, np.nan],
        "Q5_3": [0, 0, 1, 0, 0, np.nan],
    })
    meta = {"Q5": {"label": "Q5", "answer_type": "MA",
                   "rawdata_columns": ["Q5_1", "Q5_2", "Q5_3"],
                   "choices_i18n": {"1": {"en": "a"}, "2": {"en": "b"}, "3": {"en": "c"}}}}
    return df, meta


@pytest.mark.parametrize("choices", [
    [{"codes": [1, 2], "label": "Net 1+2", "type": "combine"}],      # unified choices
])
def test_ma_net_counts_each_respondent_once(choices):
    from surveyflow.steps.table.table_generator import compute_table
    df, meta = _ma_fixture()
    cols = [_col(pd.Series(True, index=df.index), "", "Total", is_total=True),
            _col(df.g == 1, "A", "G1"), _col(df.g == 2, "B", "G2")]
    blocks = compute_table(
        [{"question": "Q5", "stats": ["base", "percent"], "choices": choices}],
        cols, df, {}, {"enabled": False}, q_pos_to_meta=meta,
    )
    rows = {r.label: r for r in blocks[0].rows}
    net = rows["Net 1+2"]
    # Total: resp 0,1,3,4 picked 1 or 2 → 4 people (old sum gave 3+3 = 6 > base 5)
    assert net.counts == {0: 4, 1: 2, 2: 2}
    assert rows["Base"].counts == {0: 5, 1: 3, 2: 2}
    assert net.values[0] == pytest.approx(4 / 5)
    assert all(v <= 1 for v in net.values.values())


def test_ma_net_union_helper_and_sig():
    from surveyflow.steps.table.table_generator import (
        _code_count_ma_union, _compute_sig_ma_group,
    )
    df, _ = _ma_fixture()
    assert _code_count_ma_union(df, ["Q5_1", "Q5_2", "Q5_3"], ["1", "2"]) == 4
    assert _code_count_ma_union(df, ["Q5_1", "Q5_2", "Q5_3"], ["3"]) == 1

    # sig on the union: 100 vs 100 respondents, G1 nets 80%, G2 nets 40%
    rng = np.random.default_rng(11)
    g = np.repeat([1, 2], 100)
    hit = rng.random(200) < np.where(g == 1, .8, .4)
    which = rng.integers(1, 3, 200)
    big = pd.DataFrame({"g": g,
                        "Q5_1": ((which == 1) & hit).astype(int),
                        "Q5_2": ((which == 2) & hit).astype(int),
                        "Q5_3": (~hit).astype(int)})
    cols = [_col(big.g == 1, "A", "G1"), _col(big.g == 2, "B", "G2")]
    marks = _compute_sig_ma_group(["Q5_1", "Q5_2", "Q5_3"], ["1", "2"], big, cols, _cfg())
    assert marks[0] == "B"
    a1 = ((big.Q5_1 == 1) | (big.Q5_2 == 1))[big.g == 1].astype(float).to_numpy()
    a2 = ((big.Q5_1 == 1) | (big.Q5_2 == 1))[big.g == 2].astype(float).to_numpy()
    assert stats.ttest_ind(a1, a2, equal_var=False).pvalue < .05


# ── Total vs rest through the real banner builder ─────────────────────────────

def test_show_total_vs_rest_is_class_b_plus_c_vs_a():
    """Banner Total / Class A / Class B / Class C (show_total). With
    sig_total = "vs_rest", Total vs Class A must equal (B + C) vs A."""
    from surveyflow.steps.table.banner_builder import build_banner
    rng = np.random.default_rng(21)
    n = 600
    cls = rng.choice([1, 2, 3], n)
    q1 = np.where(cls == 1, rng.random(n) < .65, rng.random(n) < .45).astype(float) + 1  # 2 = yes
    df = pd.DataFrame({"CLASS": cls, "Q1": q1})
    meta = {"CLASS": {"label": "CLASS", "answer_type": "SA", "rawdata_columns": ["CLASS"]}}
    banner = build_banner({"banner": [{
        "label": "Class", "question": "CLASS", "show_total": True,
        "groups": [{"label": "Class A", "value": 1}, {"label": "Class B", "value": 2},
                   {"label": "Class C", "value": 3}],
    }]}, df, q_pos_to_meta=meta)

    assert [b.subgroup_label for b in banner] == ["Total", "Class A", "Class B", "Class C"]
    assert [b.letter for b in banner] == ["A", "B", "C", "D"]
    assert banner[0].is_group_total and not any(b.is_group_total for b in banner[1:])

    # Rest of Total for Class A is exactly Class B + Class C
    rest = banner[0].mask & ~banner[1].mask
    assert rest.equals(banner[2].mask | banner[3].mask)

    marks = _compute_sig_for_col("Q1", ["2"], df, banner, _cfg())["2"]   # vs_rest is the default
    a = (df.Q1[df.CLASS == 1] == 2).astype(float).to_numpy()
    bc = (df.Q1[df.CLASS != 1] == 2).astype(float).to_numpy()
    p = stats.ttest_ind(a, bc, equal_var=False).pvalue
    assert p < .05                                       # the data makes A > B+C
    assert "A" in marks[1]                               # Class A beats "rest of Total"
    assert "B" not in marks[0].upper()                   # Total does not beat Class A

    # Total vs Class B uses rest = A + C, which is higher than B → Total wins
    tb = (df.Q1[df.CLASS != 2] == 2).astype(float).to_numpy()
    b = (df.Q1[df.CLASS == 2] == 2).astype(float).to_numpy()
    p_tb = stats.ttest_ind(tb, b, equal_var=False).pvalue
    assert ("C" in marks[0].upper()) == (p_tb < .10)
