"""Rim weighting, stack datasets, coded FT, data export, codeframe import,
QMe zip input, FT reply / AI-probing columns — synthetic data only."""
import csv
import json
import zipfile

import numpy as np
import pandas as pd
import pytest

from surveyflow.steps.derive import DerivedConfigError, apply_derived, load_ft_coded


def _q(label, atype, cols, choices=None, pos=1):
    return {"label": label, "answer_type": atype, "position": pos, "rawdata_columns": cols,
            "question_i18n": {"vi": f"Câu {label}", "en": f"Q {label}"},
            "choices_i18n": {str(c): {"vi": f"v{c}", "en": f"e{c}"} for c in (choices or [])}}


META = {"questions": {
    "1": _q("GEN", "SA", ["GEN"], [1, 2], 1),
    "2": _q("AGE", "SA", ["AGE"], [1, 2, 3], 2),
    "3": _q("LIK_A", "SA", ["LIK_A"], [1, 2, 3, 4, 5], 3),
    "4": _q("LIK_B", "SA", ["LIK_B"], [1, 2, 3, 4, 5], 4),
    "5": _q("ATT_A", "MA", ["ATT_A_1", "ATT_A_2"], [1, 2], 5),
    "6": _q("ATT_B", "MA", ["ATT_B_1", "ATT_B_2"], [1, 2], 6),
    "7": _q("OPEN", "FT", ["OPEN"], [], 7),
}}


def _df(n=200, seed=0):
    rng = np.random.default_rng(seed)
    return pd.DataFrame({
        "task_id": [f"t{i}" for i in range(n)],
        "GEN": rng.choice([1, 2], n, p=[.7, .3]).astype(float),
        "AGE": rng.choice([1, 2, 3], n, p=[.5, .3, .2]).astype(float),
        "LIK_A": rng.integers(1, 6, n).astype(float),
        "LIK_B": rng.integers(1, 6, n).astype(float),
        "ATT_A_1": rng.integers(0, 2, n).astype(float), "ATT_A_2": rng.integers(0, 2, n).astype(float),
        "ATT_B_1": rng.integers(0, 2, n).astype(float), "ATT_B_2": rng.integers(0, 2, n).astype(float),
        "OPEN": ["x"] * n,
    })


# ── rim weighting ─────────────────────────────────────────────────────────────

def test_rim_weight_hits_targets():
    df, md = apply_derived(_df(), META, [{"name": "w", "op": "rim_weight", "targets": [
        {"question": "GEN", "targets": {"1": 50, "2": 50}},
        {"question": "AGE", "targets": {"1": 30, "2": 40, "3": 30}},
    ]}])
    w = df["w"]
    assert w.mean() == pytest.approx(1.0)
    for q, tg in (("GEN", {1: .5, 2: .5}), ("AGE", {1: .3, 2: .4, 3: .3})):
        got = w.groupby(df[q]).sum() / w.sum()
        for c, s in tg.items():
            assert got[c] == pytest.approx(s, abs=1e-3)
    info = md["questions"]["derived_w"]["weight_info"]
    assert info["converged"] and 0 < info["efficiency"] <= 1


def test_rim_weight_cap_and_errors(caplog):
    # 70/30 sample → 30/70 target needs weights > 1.6: cap wins, warning logged
    df, md = apply_derived(_df(), META, [{"name": "w", "op": "rim_weight", "cap": [0.5, 1.6],
                                          "targets": [{"question": "GEN", "targets": {"1": 30, "2": 70}}]}])
    assert df["w"].max() <= 1.6 + 1e-6 and df["w"].mean() == pytest.approx(1.0)
    assert not md["questions"]["derived_w"]["weight_info"]["converged"]
    assert "did not converge" in caplog.text
    with pytest.raises(DerivedConfigError, match="no target"):
        apply_derived(_df(), META, [{"name": "w", "op": "rim_weight",
                                     "targets": [{"question": "AGE", "targets": {"1": 50, "2": 50}}]}])


def test_rim_weight_used_as_table_weight():
    from surveyflow.steps.table.banner_builder import BannerColumn
    from surveyflow.steps.table.table_generator import compute_table
    from surveyflow.steps.table.table_step import _attach_weight, _build_lookup_maps
    df, md = apply_derived(_df(), META, [{"name": "w", "op": "rim_weight",
                                          "targets": [{"question": "GEN", "targets": {"1": 1, "2": 1}}]}])
    dfw = _attach_weight(df, "w", None)
    cm, qm = _build_lookup_maps(md)
    cols = [BannerColumn(group_label="T", subgroup_label="T", letter="",
                         mask=pd.Series(True, index=df.index), is_total=True)]
    blk = compute_table([{"question": "GEN", "stats": ["base", "percent"]}], cols, dfw, md,
                        {"enabled": False}, col_map=cm, q_pos_to_meta=qm, lang="en")[0]
    assert {r.label: r for r in blk.rows}["e1"].values[0] == pytest.approx(.5, abs=1e-3)


# ── stack ─────────────────────────────────────────────────────────────────────

STACK = {"name": "PT", "op": "stack", "id": {"name": "PRODUCT", "title": "Sản phẩm"},
         "items": [{"code": 1, "label": "Mẫu A"}, {"code": 2, "label": "Mẫu B"}],
         "variables": [{"name": "LIK", "sources": ["LIK_A", "LIK_B"], "title": "Liking"},
                       {"name": "ATT", "sources": ["ATT_A", "ATT_B"]}],
         "keep": ["GEN"]}


def test_stack_dataset():
    df = _df(10)
    df.loc[0, ["LIK_B", "ATT_B_1", "ATT_B_2"]] = np.nan          # t0 did not test B
    ds = {}
    main, _ = apply_derived(df, META, [STACK], datasets_out=ds)
    assert "LIK" not in main.columns                              # main data unchanged
    sdf, smd = ds["PT"]
    assert len(sdf) == 19
    a = sdf[sdf.PRODUCT == 1].set_index("task_id")
    assert a.loc["t3", "LIK"] == df.loc[3, "LIK_A"] and a.loc["t3", "ATT_2"] == df.loc[3, "ATT_A_2"]
    assert a.loc["t3", "GEN"] == df.loc[3, "GEN"]
    qs = {m["label"]: m for m in smd["questions"].values()}
    assert qs["ATT"]["rawdata_columns"] == ["ATT_1", "ATT_2"]
    assert qs["PRODUCT"]["choices_i18n"]["2"]["vi"] == "Mẫu B"
    assert qs["LIK"]["question_i18n"]["en"] == "Liking"


def test_stack_errors():
    bad = json.loads(json.dumps(STACK))
    bad["variables"][0]["sources"] = ["LIK_A", "ATT_B"]
    with pytest.raises(DerivedConfigError, match="mix answer types"):
        apply_derived(_df(5), META, [bad], datasets_out={})
    bad["variables"][0]["sources"] = ["LIK_A"]
    with pytest.raises(DerivedConfigError, match="one source per item"):
        apply_derived(_df(5), META, [bad], datasets_out={})


def test_table_on_stack_dataset(tmp_path):
    from surveyflow import Pipeline, PipelineConfig
    data = tmp_path / "data"
    data.mkdir()
    _df(30).to_csv(data / "rawdata.csv", index=False)
    (data / "metadata.json").write_text(json.dumps(META), encoding="utf-8")
    (data / "derived.json").write_text(json.dumps([STACK]), encoding="utf-8")
    dt = [{"title": "PT", "dataset": "PT", "tables": [{"sheet": "Pct", "cell_content": "percentage"}],
           "banner": [{"label": "Total", "filter": None},
                      {"label": "Product", "question": "PRODUCT",
                       "groups": [{"label": "A", "value": 1}, {"label": "B", "value": 2}]}],
           "stub": [{"question": "LIK", "stats": ["base", "percent"]}]},
          {"title": "Main", "tables": [{"sheet": "Pct", "cell_content": "percentage"}],
           "banner": [{"label": "Total", "filter": None}],
           "stub": [{"question": "GEN", "stats": ["base"]}]}]
    res = Pipeline(PipelineConfig(output_dir=str(tmp_path), skip_ingestion=True,
                                  datatable_config=dt, version="v1", skip_render=True)).run()
    b0 = {r.label: r for r in res["_table_computed"][0]["blocks"][0].rows}
    assert b0["Base"].counts == {0: 60, 1: 30, 2: 30}
    b1 = {r.label: r for r in res["_table_computed"][1]["blocks"][0].rows}
    assert b1["Base"].counts[0] == 30


# ── coded FT ──────────────────────────────────────────────────────────────────

def test_load_ft_coded(tmp_path):
    df = _df(4)
    pd.DataFrame({"resp_id": ["t0", "t2"], "OPEN_c1": [1, 0], "OPEN_c99": [0, 1]}) \
        .to_csv(tmp_path / "ft_coded.csv", index=False)
    (tmp_path / "ft_codelist_OPEN.json").write_text(json.dumps(
        {"question": "OPEN", "label": "Lý do", "codes": [{"code": 1, "label": "Giá"},
                                                        {"code": 99, "label": "No answer"}]}),
        encoding="utf-8")
    out, md = load_ft_coded(df, META, tmp_path)
    assert out["OPEN_OE_1"].tolist()[:1] == [1] and np.isnan(out["OPEN_OE_1"][1])
    m = md["questions"]["ft_OPEN_OE"]
    assert m["answer_type"] == "MA" and m["choices_i18n"]["1"]["vi"] == "Giá"
    assert m["rawdata_columns"] == ["OPEN_OE_1", "OPEN_OE_99"]
    same, _ = load_ft_coded(df, META, tmp_path / "nope")
    assert same is df


# ── codeframe import ──────────────────────────────────────────────────────────

def _write_codeframe(path):
    with pd.ExcelWriter(path) as xw:
        pd.DataFrame([["Q", "Lý do chọn"], [None, None],
                      ["CODE", "LABEL VNI", "LABEL ENG", "RECODE", "NOTES"],
                      [None, "Giá cả (NET)", None, None, None],
                      [1, "Rẻ", "Cheap", None, None],
                      [2, "Khuyến mãi", "Promo", None, None],
                      [3, "Chất lượng", "Quality", None, None],
                      [4, "Bỏ", None, "x", None]]).to_excel(xw, sheet_name="OPEN", header=False, index=False)
        pd.DataFrame([["", "", "", "", ""],
                      ["RESPONDENTID", "COLUMN NAME", "VERBATIM", "CODING", "FW CHECK"],
                      ["t0", "OPEN_Y1", "re", "1\\2", None],
                      ["t0", "OPEN_Y2", "tot", "3", None],
                      ["t1", "OPEN_Y1", "", None, None],
                      ["t2", "OPEN_Y1", "la", "7", None]]).to_excel(
            xw, sheet_name="OPEN-CODE", header=False, index=False)


def test_import_codeframe(tmp_path):
    from surveyflow.steps.ingestion.codeframe_import import import_codeframe
    cf = tmp_path / "cf.xlsx"
    _write_codeframe(cf)
    res = import_codeframe(cf, tmp_path)
    assert res["questions"]["OPEN"]["unknown_codes"] == [7]
    coded = pd.read_csv(tmp_path / "ft_coded.csv", dtype={"resp_id": str}).set_index("resp_id")
    assert coded.loc["t0", ["OPEN_c1", "OPEN_c2", "OPEN_c3"]].tolist() == [1, 1, 1]
    assert coded.loc["t1", "OPEN_c99"] == 1 and coded.loc["t2", "OPEN_c7"] == 1
    assert "OPEN_c4" not in coded.columns                     # RECODE row skipped
    cl = json.loads((tmp_path / "ft_codelist_OPEN.json").read_text(encoding="utf-8"))
    assert cl["label"] == "Lý do chọn" and cl["nets"] == [{"label": "Giá cả (NET)", "codes": [1, 2, 3]}]
    # re-import keeps other questions' columns
    pd.read_csv(tmp_path / "ft_coded.csv").assign(OTHER_c1=1).to_csv(tmp_path / "ft_coded.csv", index=False)
    import_codeframe(cf, tmp_path)
    assert "OTHER_c1" in pd.read_csv(tmp_path / "ft_coded.csv").columns


# ── data export ───────────────────────────────────────────────────────────────

def test_export_data(tmp_path):
    from surveyflow.steps.export import export_data
    df = _df(6)
    paths = export_data(df.assign(__sf_weight__=1.0, **{"Task duration": 3}), META, tmp_path, lang="vi")
    lab = pd.read_excel(paths["xlsx_label"], sheet_name="Data")
    assert set(lab["GEN"]) <= {"v1", "v2"}
    assert set(lab["ATT_A_1"].fillna("")) <= {"v1", ""}
    assert "__sf_weight__" not in lab.columns
    var = pd.read_excel(paths["xlsx_code"], sheet_name="Variables").set_index("column")
    assert var.loc["Task duration", "spss_name"] == "Task_duration"
    assert var.loc["ATT_A_2", "label"] == "Câu ATT_A — v2"
    pyreadstat = pytest.importorskip("pyreadstat")
    sav, meta = pyreadstat.read_sav(paths["sav"])
    assert meta.variable_value_labels["GEN"] == {1: "v1", 2: "v2"}
    assert meta.column_names_to_labels["LIK_A"] == "Câu LIK_A"
    assert sav["OPEN"].tolist()[0] == "x"


# ── QMe zip input + reply / probing columns ───────────────────────────────────

def test_reply_and_probing_columns(tmp_path):
    from surveyflow.steps.ingestion.export_parser import parse_export_csv
    rows = [
        ["Approve", "Reject", "ID", "Q1", "", "", "Q2", "", "", "", "Email", ""],
        ["", "", "", "", "Reply 1 - Tên", "Reply 2 - Tuổi", "", "", "", "", "", "Reply 1 - x"],
        ["", "", "", "Content", "", "", "Initial questionnaire", "Initial comment",
         "Summary", "Content", "Content", ""],
        ["x", "", "1_1", "a", "b", "c", "q", "ic", "s", "final", "e@x", "y"],
    ]
    p = tmp_path / "data_export.csv"
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    df = parse_export_csv(p)
    cols = list(df.columns)
    assert "Q1_Reply_1" in cols and "Q1_Reply_2" in cols
    assert "Q2_Initial_comment" in cols
    assert df.loc[0, "Q1_Reply_2"] == "c" and df.loc[0, "Q2_Initial_comment"] == "ic"
    assert not any(c.startswith("Email_") for c in cols)       # personal column not named


def test_qme_zip_reader(tmp_path):
    from surveyflow.steps.ingestion.flat_xlsx_import import _read_qme_zip
    z = tmp_path / "export.zip"
    with zipfile.ZipFile(z, "w") as zf:
        zf.writestr("Questions_123.csv", "Name,Type\nQ1,Single\n")
        zf.writestr("Data_123.csv", "﻿Approve,ID\nx,1_1\n")
    q, d = _read_qme_zip(z)
    assert q[1][0] == "Q1" and d[0] == ["Approve", "ID"]
    with zipfile.ZipFile(tmp_path / "bad.zip", "w") as zf:
        zf.writestr("a.csv", "x")
    with pytest.raises(ValueError, match="one Question CSV"):
        _read_qme_zip(tmp_path / "bad.zip")
