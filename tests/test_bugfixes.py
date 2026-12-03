"""Regression tests for bugs found during the docstring review — synthetic data only."""
import json

import numpy as np
import pandas as pd
import pytest

from surveyflow.steps.table.banner_builder import BannerColumn, build_banner, make_mask
from surveyflow.steps.table.table_generator import WEIGHT_COL, compute_table


def _total(df):
    return BannerColumn(group_label="Total", subgroup_label="Total", letter="",
                        mask=pd.Series(True, index=df.index), is_total=True)


def _rows(block):
    return {r.label: r for r in block.rows}


SIG = {"enabled": True, "levels": [90, 95], "method": "independent", "min_base": 5}


# ── ranking "Overall": sig on the any-rank % (not on Rank 1) ──────────────────

def test_any_rank_sig_uses_any_rank_indicator():
    n = 200
    g = np.repeat([1, 2], n // 2)
    # Rank 1 identical in both groups; item 2 ranked 2nd by ~90% of G1, ~10% of G2
    rng = np.random.default_rng(0)
    r1 = np.ones(n)
    p2 = np.where(g == 1, .9, .1)
    r2 = np.where(rng.random(n) < p2, 2.0, 3.0)
    df = pd.DataFrame({"g": g, "RK_1": r1, "RK_2": r2})
    meta = {"RK": {"label": "RK", "answer_type": "ranking", "rawdata_columns": ["RK_1", "RK_2"],
                   "choices_i18n": {"1": {"en": "a"}, "2": {"en": "b"}, "3": {"en": "c"}}}}
    cols = [_total(df),
            BannerColumn(group_label="G", subgroup_label="G1", letter="A", mask=df.g == 1),
            BannerColumn(group_label="G", subgroup_label="G2", letter="B", mask=df.g == 2)]
    blk = compute_table([{"question": "RK", "stats": ["base", "percent"], "ranking_mode": "any_rank",
                          "choices": [{"label": "b or c", "codes": [2, 3]}]}],
                        cols, df, {}, SIG, q_pos_to_meta=meta)[0].sub_blocks[0]
    rows = _rows(blk)
    assert rows["b"].values[1] > .8 and rows["b"].values[2] < .2
    assert rows["b"].sig_marks[1] == "B"            # was "" when tested on Rank 1
    assert rows["a"].sig_marks.get(1, "") == ""     # everyone ranked a → no difference
    assert rows["b or c"].row_type == "group" and rows["b or c"].values[1] == 1.0


# ── paired mode (banner_matrix) with Matrix_MA ───────────────────────────────

def test_paired_matrix_ma_sig_reads_code_columns():
    n = 100
    rng = np.random.default_rng(0)
    df = pd.DataFrame({
        "IM_r1_1": (rng.random(n) < .9).astype(float), "IM_r1_2": (rng.random(n) < .5).astype(float),
        "IM_r2_1": (rng.random(n) < .1).astype(float), "IM_r2_2": (rng.random(n) < .5).astype(float),
    })
    meta = {"IM": {"label": "IM", "answer_type": "Matrix_MA",
                   "rawdata_columns": list(df.columns),
                   "choices_i18n": {"rows": {"1": {"en": "B1"}, "2": {"en": "B2"}},
                                    "columns": {"1": {"en": "Modern"}, "2": {"en": "Cheap"}}},
                   "sub_questions": {
                       "IM_r1": {"label": "IM_r1", "row_index": 1, "rawdata_columns": ["IM_r1_1", "IM_r1_2"]},
                       "IM_r2": {"label": "IM_r2", "row_index": 2, "rawdata_columns": ["IM_r2_1", "IM_r2_2"]}}}}
    all_ = pd.Series(True, index=df.index)
    cols = [BannerColumn(group_label="Total", subgroup_label="B1", letter="A", mask=all_, matrix_row_code="1"),
            BannerColumn(group_label="Total", subgroup_label="B2", letter="B", mask=all_, matrix_row_code="2")]
    rows = _rows(compute_table([{"question": "IM", "stats": ["base", "percent"]}],
                               cols, df, {}, SIG, q_pos_to_meta=meta)[0])
    assert rows["Modern"].values[0] > .8 and rows["Modern"].values[1] < .2
    assert rows["Modern"].sig_marks[0] == "B"
    assert rows["Cheap"].sig_marks.get(0, "") == "" and rows["Cheap"].sig_marks.get(1, "") == ""


# ── Matrix_NUM: stats without factor, value rows ──────────────────────────────

def test_matrix_num_stats_and_percent():
    df = pd.DataFrame({"N_r1": [1.0, 2, 2, 5], "N_r2": [10.0, 20, np.nan, 30]})
    meta = {"N": {"label": "N", "answer_type": "Matrix_NUM", "rawdata_columns": ["N_r1", "N_r2"],
                  "choices_i18n": {"rows": {"1": {"en": "x"}, "2": {"en": "y"}}},
                  "sub_questions": {
                      "N_r1": {"label": "N_r1", "row_index": 1, "row_label": "x", "rawdata_columns": ["N_r1"]},
                      "N_r2": {"label": "N_r2", "row_index": 2, "row_label": "y", "rawdata_columns": ["N_r2"]}}}}
    blocks = compute_table([{"question": "N", "stats": ["base", "percent", "mean", "median"]}],
                           [_total(df)], df, {}, {"enabled": False}, q_pos_to_meta=meta)
    r1, r2 = _rows(blocks[0]), _rows(blocks[1])
    assert r1["Mean"].values[0] == pytest.approx(2.5) and r2["Mean"].values[0] == pytest.approx(20)
    assert r1["Median"].values[0] == pytest.approx(2)
    assert r1["2"].values[0] == pytest.approx(.5)                 # value rows, largest first
    assert [r.label for r in blocks[0].rows if r.row_type == "percent"] == ["5", "2", "1"]


# ── custom_ref ────────────────────────────────────────────────────────────────

def test_custom_ref_stub_filter_supports_range_and_not():
    df = pd.DataFrame({"AGE": [18, 25, 40, 60], "S": [1, 2, 1, 2]})
    meta = {"AGE": {"label": "AGE", "answer_type": "NUM", "rawdata_columns": ["AGE"], "choices_i18n": {}},
            "S": {"label": "S", "answer_type": "SA", "rawdata_columns": ["S"], "choices_i18n": {}}}
    defs = {"Grp": [{"label": "Young", "filter": {"question": "AGE", "range": [None, 30]}},
                    {"label": "Not S1", "filter": {"not": {"question": "S", "codes": [1]}}},
                    {"label": "Legacy negate", "filter": {"question": "S", "codes": [1], "negate": True}}]}
    rows = _rows(compute_table([{"type": "custom_ref", "ref": "Grp", "stats": ["percent"]}],
                               [_total(df)], df, {}, {"enabled": False}, q_pos_to_meta=meta,
                               col_map={"AGE": "AGE", "S": "S"}, custom_defs=defs)[0])
    assert rows["Young"].counts[0] == 2
    assert rows["Not S1"].counts[0] == 2 and rows["Legacy negate"].counts[0] == 2


def test_custom_ref_levels_show_total_is_group_total():
    df = pd.DataFrame({"S": [1, 2, 1, 2], "B": [1, 1, 2, 2]})
    meta = {"S": {"label": "S", "answer_type": "SA", "rawdata_columns": ["S"], "choices_i18n": {}},
            "B": {"label": "B", "answer_type": "SA", "rawdata_columns": ["B"], "choices_i18n": {}}}
    cfg = {"banner": [{"type": "custom_ref", "ref": "Grp", "label": "Users",
                       "levels": [{"question": "B", "show_total": True,
                                   "groups": [{"label": "b1", "value": 1}, {"label": "b2", "value": 2}]}]}]}
    cols = build_banner(cfg, df, col_map={"S": "S", "B": "B"}, q_pos_to_meta=meta,
                        custom_defs={"Grp": [{"label": "S1", "filter": {"question": "S", "codes": [1]}}]})
    totals = [c for c in cols if c.subgroup_label == "Total"]
    assert totals and all(c.is_group_total for c in totals)
    assert not any(c.is_group_total for c in cols if c.subgroup_label != "Total")


def test_make_mask_matches_codes_stored_as_text():
    df = pd.DataFrame({"S": ["1", "2", "1.0", None]})
    assert make_mask(df, "S", value=1, values=None).tolist() == [True, False, True, False]
    assert make_mask(df, "S", value=None, values=[2]).tolist() == [False, True, False, False]


# ── render_xlsx from stored table_results keeps weight / content_sheet ────────

def test_table_results_roundtrip_keeps_render_options():
    from surveyflow.steps.table.table_step import TableStep
    res = [{"table_index": 0, "title": "T", "sub_title": "S", "tables": [], "banner_cols": [],
            "blocks": [], "weight": "w_rim", "content_sheet": False}]
    cfg = TableStep()._from_table_results(res)[0]["cfg"]
    assert cfg["weight"] == "w_rim" and cfg["content_sheet"] is False


# ── ingestion: unknown province → code 9000+ (never NaN) ──────────────────────

def test_area_recode_unknown_province_gets_code(tmp_path):
    from surveyflow.steps.ingestion.export_parser import recode_area_questions
    meta = {"questions": {"1": {"label": "AREA", "synthetic_type": "area", "choices_i18n": {}}}}
    df = pd.DataFrame({"AREA": ["Zeta Town", "Alpha City", "Zeta Town", np.nan]})
    recode_area_questions(df, meta, tmp_path / "metadata.json")
    assert df["AREA"].tolist()[:3] == [9001, 9000, 9001] and np.isnan(df["AREA"][3])
    ch = meta["questions"]["1"]["choices_i18n"]
    assert ch["9000"]["vi"] == "Alpha City" and ch["9001"]["vi"] == "Zeta Town"



def test_area_recode_district_province_uses_province_code(tmp_path):
    # Câu area chọn tới cấp quận: QMe export "Quận; Tỉnh" → mã tỉnh, không phải 9000+
    from surveyflow.steps.ingestion.export_parser import recode_area_questions
    meta = {"questions": {"1": {"label": "AREA", "synthetic_type": "area", "choices_i18n": {}}}}
    df = pd.DataFrame({"AREA": ["Cầu Giấy; Hà Nội", "Gò Vấp; Hồ Chí Minh",
                                "Hà Nội", "Phố Lạ; Tỉnh Lạ"]})
    recode_area_questions(df, meta, tmp_path / "metadata.json")
    assert df["AREA"].tolist() == [12, 11, 12, 9000]
    assert meta["questions"]["1"]["choices_i18n"]["9000"]["vi"] == "Phố Lạ; Tỉnh Lạ"


def test_encode_records_area_district_province():
    from surveyflow.steps.ingestion.data_parser import _area_alias_code
    assert _area_alias_code("Ninh Kiều; Cần Thơ") == 10
    assert _area_alias_code(" dầu tiếng ;  bình dương ") == 16
    assert _area_alias_code("Đà Nẵng") == 14
    assert _area_alias_code("Không rõ") is None

# ── quality: contradiction rules given as a list ──────────────────────────────

def test_quality_condition_list_is_and():
    from surveyflow.steps.quality.checker import describe_condition, eval_condition_vec
    df = pd.DataFrame({"A": [1, 1, 2], "B": [1, 2, 1]})
    l2q = {"A": {"label": "A", "answer_type": "SA", "rawdata_columns": ["A"]},
           "B": {"label": "B", "answer_type": "SA", "rawdata_columns": ["B"]}}
    rules = [{"question": "A", "operator": "equal", "codes": [1]},
             {"question": "B", "operator": "equal", "codes": [1]}]
    assert eval_condition_vec(rules, df, l2q).tolist() == [True, False, False]
    assert "AND" in describe_condition(rules)
    assert eval_condition_vec({"question": "A", "operator": "equal", "codes": []}, df, l2q).sum() == 0


# ── minor ─────────────────────────────────────────────────────────────────────

def test_rim_weight_rejects_zero_iterations():
    from surveyflow.steps.derive import DerivedConfigError, apply_derived
    meta = {"questions": {"1": {"label": "G", "answer_type": "SA", "position": 1,
                                "rawdata_columns": ["G"], "choices_i18n": {}}}}
    with pytest.raises(DerivedConfigError, match="max_iter"):
        apply_derived(pd.DataFrame({"G": [1.0, 2.0]}), meta,
                      [{"name": "w", "op": "rim_weight", "max_iter": 0,
                        "targets": [{"question": "G", "targets": {"1": 1, "2": 1}}]}])


def test_codeframe_without_code_sheets_has_clear_error(tmp_path):
    from surveyflow.steps.ingestion.codeframe_import import import_codeframe
    p = tmp_path / "cf.xlsx"
    pd.DataFrame([["Q", "x"], [None, None], ["CODE", "LABEL VNI"], [1, "a"]]) \
        .to_excel(p, sheet_name="OPEN", header=False, index=False)
    with pytest.raises(ValueError, match="no coded respondent"):
        import_codeframe(p, tmp_path)


def test_weighted_kmeans_unit_weights_match_and_weights_move_centres():
    from surveyflow.steps.analysis import methods as M
    rng = np.random.default_rng(1)
    X = np.vstack([rng.normal(0, .3, (30, 2)), rng.normal(4, .3, (30, 2))])
    lab0, C0, i0 = M.kmeans(X, 2)
    lab1, C1, i1 = M.kmeans(X, 2, w=np.ones(60))
    assert (lab0 == lab1).all() and i0 == pytest.approx(i1)
    w = np.ones(60)
    w[0] = 50.0                                     # one heavy point pulls its centre
    _, Cw, _ = M.kmeans(X, 2, w=w)
    j = int(np.argmin(((Cw - X[0]) ** 2).sum(1)))
    assert ((Cw[j] - X[0]) ** 2).sum() < ((C0[np.argmin(((C0 - X[0]) ** 2).sum(1))] - X[0]) ** 2).sum()


def test_penalty_raw_column_gets_default_groups(tmp_path):
    from surveyflow.steps.analysis import run_analyses
    df = pd.DataFrame({"OL": [9.0, 8, 4, 3, 7, 6], "JAR_X": [3.0, 3, 1, 5, 3, 2]})
    res = run_analyses(df, {"questions": {}},
                       [{"type": "penalty", "name": "P", "overall": "OL",
                         "attributes": [{"question": "JAR_X", "jar": [3]}]}], tmp_path / "a.xlsx")
    groups = set(res["P"]["blocks"][0][2]["group"])
    assert {"Too little", "Too much", "JAR"} <= groups


def test_profile_status_default_python_api():
    from surveyflow import PipelineConfig
    assert PipelineConfig().profile_status == ["approved", "pending"]


# ── ingestion: reply / probing columns ────────────────────────────────────────

def _export(tmp_path, rows):
    import csv
    p = tmp_path / "data_export.csv"
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    return p


def test_probing_with_single_annotation_row(tmp_path):
    """Real QMe exports can have only the "Content / Initial comment" row."""
    from surveyflow.steps.ingestion.export_parser import parse_export_csv
    p = _export(tmp_path, [
        ["Approve", "ID", "Q13", "", "", "", ""],
        ["", "", "Content", "Initial questionnaire", "Initial comment",
         "Probing questionnaire - 1", "Comment from respondent - 1"],
        ["x", "1_1", "final", "q?", "first", "why?", "because"],
    ])
    df = parse_export_csv(p)
    assert "Q13_Initial_comment" in df.columns and df.loc[0, "Q13_Initial_comment"] == "first"
    assert df.loc[0, "Q13"] == "final"


def test_reply_numbering_when_question_column_is_reply_1(tmp_path):
    from surveyflow.steps.ingestion.export_parser import parse_export_csv
    p = _export(tmp_path, [
        ["Approve", "ID", "CO", "", ""],
        ["", "", "Reply 1 - Tên", "Reply 1 - MST", "Reply 2 - Địa chỉ"],
        ["", "", "Content", "", ""],
        ["x", "1_1", "a", "b", "c"],
    ])
    df = parse_export_csv(p)
    assert [c for c in df.columns if c.startswith("CO")] == ["CO", "CO_Reply_2", "CO_Reply_3"]
