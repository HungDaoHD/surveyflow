"""Derived variables (data/derived.json) — synthetic data only."""
import json

import numpy as np
import pandas as pd
import pytest

from surveyflow.steps.derive import DerivedConfigError, apply_derived
from surveyflow.steps.table.banner_builder import eval_filter


def _q(label, atype, cols, choices=None, pos=1):
    return {"label": label, "answer_type": atype, "position": pos,
            "rawdata_columns": cols,
            "choices_i18n": {str(c): {"vi": f"v{c}", "en": f"e{c}"} for c in (choices or [])}}


META = {"questions": {
    "1": _q("AGE", "NUM", ["AGE"], pos=1),
    "2": _q("TOM", "SA", ["TOM"], [1, 2, 3], pos=2),
    "3": _q("AW", "MA", ["AW_1", "AW_2", "AW_3"], [1, 2, 3], pos=3),
    "4": _q("RK", "ranking", ["RK_1", "RK_2"], [1, 2, 3], pos=4),
    "5": _q("SP", "NUM", ["SP"], pos=5),
}}


def _df():
    return pd.DataFrame({
        "task_id": ["a", "b", "c", "d", "e"],
        "AGE":  [19, 25, 34, 50, np.nan],
        "TOM":  [1, 2, np.nan, 3, 1],
        "AW_1": [1, 0, np.nan, 1, 0],
        "AW_2": [0, 1, np.nan, 1, 0],
        "AW_3": [0, 0, np.nan, 1, 0],
        "RK_1": [2, 1, np.nan, 3, 1],
        "RK_2": [1, np.nan, np.nan, 2, 3],
        "SP":   [10, 0, 5, np.nan, 2],
    })


def _run(cfg, df=None, meta=None):
    return apply_derived(df if df is not None else _df(), meta or META, cfg)


def _meta_of(md, name):
    return md["questions"][f"derived_{name}"]


def test_recode_sa_ranges_first_match_and_else():
    df, md = _run([{"name": "AGEG", "op": "recode", "title": "Nhóm tuổi", "choices": [
        {"code": 1, "label": "18-24", "filter": {"question": "AGE", "range": [18, 24]}},
        {"code": 2, "label": "25+",   "filter": {"question": "AGE", "range": [25, None]}},
        {"code": 3, "label": "dup",   "filter": {"question": "AGE", "range": [0, 200]}},
    ], "else": {"code": 9, "label": "Unknown"}}])
    assert df["AGEG"].tolist() == [1, 2, 2, 2, 9]          # first match wins; NaN age → else
    m = _meta_of(md, "AGEG")
    assert m["answer_type"] == "SA" and m["choices_i18n"]["9"]["vi"] == "Unknown"
    assert m["question_i18n"] == {"vi": "Nhóm tuổi", "en": "Nhóm tuổi"}
    assert m["position"] > 5


def test_recode_ma_with_base_and_not():
    df, _ = _run([{"name": "SEG", "op": "recode", "answer_type": "MA",
                   "base": {"question": "TOM", "codes": [1, 2, 3]},
                   "choices": [
                       {"code": 1, "label": "Aware A", "filter": {"question": "AW", "codes": [1]}},
                       {"code": 2, "label": "Not TOM 1", "filter": {"not": {"question": "TOM", "codes": [1]}}},
                   ]}])
    assert df["SEG_1"].tolist()[:2] == [1, 0] and np.isnan(df["SEG_1"][2])   # c not in base
    assert df["SEG_2"].tolist() == [0, 1, pytest.approx(np.nan, nan_ok=True), 1, 0]


def test_compute_and_functions():
    df, md = _run([
        {"name": "X", "op": "compute", "expr": "[AGE] * 2 + [SP] / [SP]"},
        {"name": "T", "op": "compute", "expr": "sum([AGE], [SP])"},
        {"name": "F", "op": "compute", "expr": "[AGE] + [SP]", "fillna": 0, "round": 0},
    ])
    assert df["X"].tolist()[:1] == [39] and np.isnan(df["X"][1])            # 0/0 → NaN
    assert df["T"].tolist() == [29, 25, 39, 50, 2]                          # skips NaN
    assert df["F"].tolist() == [29, 25, 39, 50, 2]
    assert _meta_of(md, "X")["answer_type"] == "NUM"
    with pytest.raises(DerivedConfigError, match="only numbers"):
        _run([{"name": "B", "op": "compute", "expr": "__import__('os')"}])
    with pytest.raises(DerivedConfigError, match="count_ma"):
        _run([{"name": "B", "op": "compute", "expr": "[AW] + 1"}])


def test_count_ma():
    df, _ = _run([{"name": "NAW", "op": "count_ma", "question": "AW"},
                  {"name": "NAW12", "op": "count_ma", "question": "AW", "codes": [1, 2]}])
    assert df["NAW"].tolist()[:2] == [1, 1] and np.isnan(df["NAW"][2]) and df["NAW"][3] == 3
    assert df["NAW12"][3] == 2


def test_combine_sa_and_ma():
    df, md = _run([{"name": "ANY", "op": "combine", "sources": ["TOM", "AW"]}])
    # code 1: TOM=1 (a, e) or AW_1 (a, d)
    # c answered neither TOM nor AW → outside the base (NaN)
    assert df["ANY_1"].fillna(-1).tolist() == [1, 0, -1, 1, 1]
    assert df["ANY_3"].fillna(-1).tolist() == [0, 0, -1, 1, 0]
    m = _meta_of(md, "ANY")
    assert m["answer_type"] == "MA" and list(m["choices_i18n"]) == ["1", "2", "3"]
    df2, _ = _run([{"name": "ANY", "op": "combine", "sources": ["TOM", "AW"],
                    "choices": [{"code": 2, "label": "Two"}]}],
                  df=_df().assign(TOM=[1, 2, np.nan, 3, 1]))
    assert list(c for c in df2.columns if c.startswith("ANY_")) == ["ANY_2"]


def test_ranking_score():
    df, md = _run([{"name": "RS", "op": "ranking_score", "question": "RK"}])
    # default scores rank1=2, rank2=1
    assert df["RS_n1"].tolist()[:2] == [1, 2]
    assert df["RS_n2"][0] == 2 and np.isnan(df["RS_n2"][1])        # b did not rank 2
    assert np.isnan(df["RS_n1"][2])                                # c ranked nothing
    assert _meta_of(md, "RS")["answer_type"] == "multiplenumber"


def test_chaining_and_errors():
    df, _ = _run([
        {"name": "NAW", "op": "count_ma", "question": "AW"},
        {"name": "HEAVY", "op": "recode", "choices": [
            {"code": 1, "label": "2+", "filter": {"question": "NAW", "range": [2, None]}}]},
    ])
    assert df["HEAVY"][3] == 1
    for bad, msg in [
        ({"name": "AGE", "op": "compute", "expr": "1"}, "already exists"),
        ({"name": "1x", "op": "compute", "expr": "1"}, "must start"),
        ({"name": "Z", "op": "nope"}, "'op'"),
        ({"name": "Z", "op": "count_ma", "question": "TOM"}, "MA"),
        ({"name": "Z", "op": "combine", "sources": ["NOPE"]}, "not found"),
    ]:
        with pytest.raises(DerivedConfigError, match=msg):
            _run([bad])


def test_inputs_not_mutated():
    df0, md0 = _df(), json.loads(json.dumps(META))
    apply_derived(df0, md0, [{"name": "X", "op": "compute", "expr": "[AGE]"}])
    assert "X" not in df0.columns and "derived_X" not in md0["questions"]


def test_derived_usable_in_table():
    from surveyflow.steps.table.banner_builder import BannerColumn
    from surveyflow.steps.table.table_generator import compute_table
    from surveyflow.steps.table.table_step import _build_lookup_maps
    df, md = _run([{"name": "ANY", "op": "combine", "sources": ["TOM", "AW"]}])
    col_map, qm = _build_lookup_maps(md)
    cols = [BannerColumn(group_label="T", subgroup_label="T", letter="",
                         mask=pd.Series(True, index=df.index), is_total=True)]
    blk = compute_table([{"question": "ANY", "stats": ["base", "percent"]}], cols, df, md,
                        {"enabled": False}, col_map=col_map, q_pos_to_meta=qm, lang="en")[0]
    rows = {r.label: r for r in blk.rows}
    assert rows["Base"].counts[0] == 4 and rows["e1"].counts[0] == 3


def test_eval_filter_range_open_bounds():
    df = _df()
    m = eval_filter(df, {"question": "AGE", "range": [None, 25]})
    assert m.tolist() == [True, True, False, False, False]


def test_pipeline_applies_derived_json(tmp_path):
    from surveyflow import Pipeline, PipelineConfig
    data = tmp_path / "data"
    data.mkdir()
    _df().to_csv(data / "rawdata.csv", index=False)
    (data / "metadata.json").write_text(json.dumps(META), encoding="utf-8")
    (data / "derived.json").write_text(json.dumps(
        [{"name": "NAW", "op": "count_ma", "question": "AW"}]), encoding="utf-8")
    dt = [{"title": "T", "tables": [{"sheet": "Pct", "cell_content": "percentage"}],
           "banner": [{"label": "Total", "filter": None}],
           "stub": [{"question": "NAW", "stats": ["base", "mean"]}]}]
    res = Pipeline(PipelineConfig(output_dir=str(tmp_path), skip_ingestion=True,
                                  datatable_config=dt, version="v1", skip_render=True)).run()
    blk = res["_table_computed"][0]["blocks"][0]
    assert {r.label: r for r in blk.rows}["Mean"].values[0] == pytest.approx((1 + 1 + 3 + 0) / 4)
    assert "NAW" not in pd.read_csv(data / "rawdata.csv").columns       # disk untouched
