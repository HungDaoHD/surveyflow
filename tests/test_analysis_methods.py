"""Advanced analysis (GĐ6) — synthetic data only."""
import json

import numpy as np
import pandas as pd
import pytest
from scipy import stats

from surveyflow.steps.analysis import AnalysisConfigError, run_analyses
from surveyflow.steps.analysis import methods as M


# ── methods ───────────────────────────────────────────────────────────────────

def test_penalty_hand_computed():
    ol = pd.Series([9, 8, 7, 4, 3, 6, 9, 2], dtype=float)
    x = pd.Series([3, 3, 3, 1, 1, 5, 3, 5], dtype=float)
    res = M.penalty(ol, [{"name": "SW", "x": x, "jar": [3],
                          "groups": [{"label": "Too little", "codes": [1, 2]},
                                     {"label": "Too much", "codes": [4, 5]}]}], min_pct=0.2)
    r = res.set_index("group")
    jar_mean = np.mean([9, 8, 7, 9])
    assert r.loc["Too little", "penalty"] == pytest.approx(jar_mean - 3.5)
    assert r.loc["Too little", "pct_group"] == pytest.approx(2 / 8)
    assert r.loc["Too much", "weighted_penalty"] == pytest.approx(2 / 8 * (jar_mean - 4))
    assert bool(r.loc["Too little", "flag"]) and r.loc["JAR", "pct_group"] == pytest.approx(.5)


def test_psm_curves_and_points():
    df = pd.DataFrame({"too_cheap": [10, 20, 30, 40], "cheap": [20, 30, 40, 50],
                       "expensive": [40, 50, 60, 70], "too_expensive": [50, 60, 70, 80]}, dtype=float)
    res = M.psm(df, remove_outlier=False)
    c = res["curves"].set_index("price")
    assert c.loc[30, "too_cheap"] == pytest.approx(.5)      # share with too_cheap ≥ 30
    assert c.loc[50, "expensive"] == pytest.approx(.5)      # share with expensive ≤ 50
    # too_cheap ≥ p falls and too_expensive ≤ p rises → OPP between them
    assert 30 <= res["OPP"] <= 50
    assert res["PMC"] <= res["OPP"] <= res["PME"]
    w = pd.Series([1.0] * 4)
    assert M.psm(df, w * 5, remove_outlier=False)["IDP"] == pytest.approx(res["IDP"])


def test_correlation_matches_scipy():
    rng = np.random.default_rng(0)
    y = pd.Series(rng.normal(size=80))
    x = pd.Series(y * .5 + rng.normal(size=80))
    x[3] = np.nan
    for meth, fn in (("pearson", stats.pearsonr), ("spearman", stats.spearmanr),
                     ("kendall", stats.kendalltau)):
        r = M.correlation(y, {"x": x}, meth).iloc[0]
        ok = x.notna()
        er, ep = fn(y[ok], x[ok])
        assert r["r"] == pytest.approx(er) and r["p_value"] == pytest.approx(ep, rel=1e-4)
        assert r["n"] == 79
    # unit weights == unweighted pearson
    assert M.correlation(y, {"x": x}, "pearson", pd.Series(1.0, index=y.index)).iloc[0]["r"] \
        == pytest.approx(stats.pearsonr(y[x.notna()], x.dropna())[0])


def test_regression_matches_lstsq():
    rng = np.random.default_rng(1)
    X = pd.DataFrame(rng.normal(size=(100, 2)), columns=["a", "b"])
    y = 1 + 2 * X.a - X.b + rng.normal(scale=.5, size=100)
    res = M.regression(y, X)
    tab = res["coefficients"].set_index("variable")
    lr = stats.linregress(X.a, y)                      # single-x sanity check below
    b = np.linalg.lstsq(np.column_stack([np.ones(100), X]), y, rcond=None)[0]
    assert tab["b"].to_numpy() == pytest.approx(b)
    assert tab.loc["a", "beta"] == pytest.approx(b[1] * X.a.std(ddof=0) / y.std(ddof=0))
    one = M.regression(y, X[["a"]])["coefficients"].set_index("variable")
    assert one.loc["a", "b"] == pytest.approx(lr.slope) and one.loc["a", "se"] == pytest.approx(lr.stderr)
    assert one.loc["a", "p_value"] == pytest.approx(lr.pvalue, rel=1e-6)
    assert 0.8 < res["r2"] < 1 and tab.loc["a", "vif"] == pytest.approx(1, abs=.1)


def test_kda_quadrants():
    rng = np.random.default_rng(2)
    X = pd.DataFrame(rng.integers(1, 6, size=(200, 4)).astype(float), columns=list("abcd"))
    X["a"] += 1
    y = X.a * 2 + X.b + rng.normal(size=200)
    res = M.kda(y, X).set_index("variable")
    assert res.loc["a", "quadrant"] == "Key strength"
    assert res.loc["c", "importance_z"] < 0
    res2 = M.kda(y, X, importance="correlation").set_index("variable")
    assert res2.loc["a", "importance"] == pytest.approx(stats.pearsonr(X.a, y)[0])


def test_ca_inertia_equals_chi2_over_n():
    t = pd.DataFrame([[30, 10, 5], [10, 30, 10], [5, 10, 40], [20, 20, 20]],
                     index=["i1", "i2", "i3", "i4"], columns=["A", "B", "C"])
    res = M.correspondence(t)
    chi2 = stats.chi2_contingency(t, correction=False)[0]
    assert res["inertia"]["inertia"].sum() == pytest.approx(chi2 / t.to_numpy().sum())
    assert res["nearest"]["A"][0] == "i1" and res["nearest"]["C"][0] == "i3"


def test_kmeans_recovers_clusters_and_knee():
    rng = np.random.default_rng(3)
    X = np.vstack([rng.normal(c, .3, size=(50, 2)) for c in ((0, 0), (5, 5), (0, 5))])
    lab, C, _ = M.kmeans(X, 3)
    for g in range(3):
        assert len(set(lab[g * 50:(g + 1) * 50])) == 1
    ks = list(range(2, 9))
    assert M.knee(ks, [M.kmeans(X, k)[2] for k in ks]) == 3
    assert (M.kmeans(X, 3)[0] == lab).all()                   # deterministic (seed)


# ── runner + xlsx ─────────────────────────────────────────────────────────────

def _meta():
    def q(label, atype, cols, ch=None):
        return {"label": label, "answer_type": atype, "position": 1, "rawdata_columns": cols,
                "question_i18n": {"vi": label, "en": label},
                "choices_i18n": {str(c): {"vi": f"c{c}", "en": f"c{c}"} for c in (ch or [])}}
    return {"questions": {
        "1": q("OL", "SA", ["OL"], range(1, 10)), "2": q("SW", "SA", ["SW"], range(1, 6)),
        "3": q("A1", "SA", ["A1"], range(1, 6)), "4": q("A2", "SA", ["A2"], range(1, 6)),
        "5": q("BR", "SA", ["BR"], [1, 2, 3]), "6": q("IMG", "MA", ["IMG_1", "IMG_2", "IMG_3"], [1, 2, 3]),
        "7": q("P1", "NUM", ["P1"]), "8": q("P2", "NUM", ["P2"]), "9": q("P3", "NUM", ["P3"]),
        "10": q("P4", "NUM", ["P4"]),
    }}


def _data(n=120, seed=5):
    rng = np.random.default_rng(seed)
    p1 = rng.integers(5, 15, n).astype(float)
    a1 = rng.integers(1, 6, n).astype(float)
    return pd.DataFrame({
        "task_id": [f"t{i}" for i in range(n)],
        "OL": np.clip(a1 + rng.integers(0, 5, n), 1, 9).astype(float),
        "SW": rng.integers(1, 6, n).astype(float), "A1": a1,
        "A2": rng.integers(1, 6, n).astype(float), "BR": rng.integers(1, 4, n).astype(float),
        "IMG_1": rng.integers(0, 2, n).astype(float), "IMG_2": rng.integers(0, 2, n).astype(float),
        "IMG_3": rng.integers(0, 2, n).astype(float),
        "P1": p1, "P2": p1 + 5, "P3": p1 + 10, "P4": p1 + 15,
    })


CFG = [
    {"type": "penalty", "name": "Penalty", "overall": "OL",
     "attributes": [{"question": "SW", "jar": [3]}], "by": "BR"},
    {"type": "psm", "name": "PSM", "too_cheap": "P1", "cheap": "P2", "expensive": "P3",
     "too_expensive": "P4"},
    {"type": "correlation", "name": "Corr", "y": "OL", "x": ["A1", "A2"], "method": "spearman"},
    {"type": "regression", "name": "Reg", "y": ["OL"], "x": ["A1", "A2"], "weight": "w"},
    {"type": "kda", "name": "KDA", "y": "OL", "x": ["A1", "A2", "SW"]},
    {"type": "ca", "name": "CA", "brand": "BR", "attributes": "IMG"},
    {"type": "kmeans", "name": "Seg", "x": ["A1", "A2", "SW"], "k": 3,
     "filter": {"question": "BR", "codes": [1, 2]}},
]


def test_run_analyses_writes_xlsx(tmp_path):
    df = _data().assign(w=1.0)
    out = tmp_path / "analysis.xlsx"
    res = run_analyses(df, _meta(), CFG, out, lang="en")
    assert set(res) == {a["name"] for a in CFG}
    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert wb.sheetnames[0] == "Index" and "PSM" in wb.sheetnames
    assert len(wb["KDA"]._charts) == 1 and len(wb["PSM"]._charts) == 1
    assert res["Seg"]["info"]["k"] == 3 and res["Seg"]["info"]["n"] < 120
    assert len([b for b in res["Penalty"]["blocks"] if b[0] == "table"]) == 3   # one per brand


def test_psm_invalid_order(tmp_path):
    df = _data()
    df.loc[0, "P2"] = 1                                  # cheap < too_cheap
    cfg = [CFG[1]]
    with pytest.raises(AnalysisConfigError, match="t0"):
        run_analyses(df, _meta(), cfg, tmp_path / "a.xlsx")
    res = run_analyses(df, _meta(), [dict(CFG[1], invalid="drop")], tmp_path / "a.xlsx")
    assert res["PSM"]["blocks"][1][2].set_index("item").loc["invalid order", "n"] == 1


def test_config_errors(tmp_path):
    with pytest.raises(AnalysisConfigError, match="'type'"):
        run_analyses(_data(), _meta(), [{"type": "x", "name": "a"}], tmp_path / "a.xlsx")
    with pytest.raises(AnalysisConfigError, match="no column"):
        run_analyses(_data(), _meta(), [{"type": "correlation", "name": "a", "y": "NOPE", "x": ["A1"]}],
                     tmp_path / "a.xlsx")


def test_kmeans_derived_and_pipeline(tmp_path):
    from surveyflow import Pipeline, PipelineConfig
    data = tmp_path / "data"
    data.mkdir()
    _data().to_csv(data / "rawdata.csv", index=False)
    (data / "metadata.json").write_text(json.dumps(_meta()), encoding="utf-8")
    (data / "derived.json").write_text(json.dumps(
        [{"name": "SEG", "op": "kmeans", "x": ["A1", "A2", "SW"], "k": 3}]), encoding="utf-8")
    (tmp_path / "analysis").mkdir()
    (tmp_path / "analysis" / "analysis.json").write_text(json.dumps(
        [{"type": "kmeans", "name": "Seg", "x": ["A1", "A2", "SW"], "k": 3},
         {"type": "correlation", "name": "Corr", "y": "OL", "x": ["A1"], "filter": {"question": "SEG", "codes": [1]}}]),
        encoding="utf-8")
    res = Pipeline(PipelineConfig(output_dir=str(tmp_path), skip_ingestion=True,
                                  analysis_config=True, version="v1")).run()
    assert (tmp_path / "v1" / "analysis.xlsx").exists()
    seg = res["rawdata"]["SEG"]
    sizes = res["analysis_results"]["Seg"]["blocks"][0][2]["n"].tolist()
    assert sorted(seg.value_counts().tolist(), reverse=True) == sizes      # same segments
