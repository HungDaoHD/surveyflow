"""FT verbatim coding: normalisation, stable codes, net/combine — synthetic data only."""
import unicodedata

import pandas as pd
import pytest

from surveyflow.steps.table.banner_builder import BannerColumn
from surveyflow.steps.table.ft_codes import (
    ft_code_series, ft_render_plan, merge_ft_codes, norm_key, norm_text,
)
from surveyflow.steps.table.table_generator import compute_table

META = {
    "FT1": {"label": "FT1", "answer_type": "FT", "rawdata_columns": ["FT1"]},
    "G": {"label": "G", "answer_type": "SA", "rawdata_columns": ["G"],
          "choices_i18n": {"1": {"en": "m"}, "2": {"en": "f"}}},
}


def _df():
    return pd.DataFrame({
        "G":   [1, 1, 1, 2, 2, 2, 2],
        "FT1": ["Ngon", "ngon ", "Giá rẻ", "NGON", "giá  rẻ", None, "Tiện"],
    })


def _cols(df):
    return [
        BannerColumn(group_label="Total", subgroup_label="Total", letter="",
                     mask=pd.Series(True, index=df.index), is_total=True),
        BannerColumn(group_label="G", subgroup_label="m", letter="A", mask=df.G == 1),
        BannerColumn(group_label="G", subgroup_label="f", letter="B", mask=df.G == 2),
    ]


def _run(df, stub):
    return compute_table([stub], _cols(df), df, {}, {"enabled": False},
                         q_pos_to_meta=META, col_map={k: k for k in META})[0]


# ── normalisation ─────────────────────────────────────────────────────────────

def test_norm_case_whitespace_nfc():
    nfd = unicodedata.normalize("NFD", "Giá rẻ")
    assert nfd != "Giá rẻ"
    assert norm_key(nfd) == norm_key("  GIÁ   RẺ ") == "giárẻ"
    assert norm_text(None) == norm_text(float("nan")) == norm_text("  ") == ""


def test_norm_strips_edge_punctuation_and_symbols():
    assert norm_key("Oreo |") == norm_key("(oreo).") == norm_key("- OREO!!") == "oreo"
    assert norm_text("Country Ma'am") == "Country Ma'am"      # inner punctuation kept
    assert norm_text("C++") == "C"                            # edge symbols stripped
    assert norm_text("...") == "..." and norm_text(" - ") == "-"  # all-punctuation kept


# ── merge ─────────────────────────────────────────────────────────────────────

def test_merge_first_time_by_frequency():
    m = merge_ft_codes(_df().FT1)
    assert [(e["code"], e["text"], e["count"]) for e in m] == [
        (1, "Ngon", 3), (2, "Giá rẻ", 2), (3, "Tiện", 1)]
    assert all(e["is_new"] for e in m)


def test_merge_keeps_saved_codes_and_appends_new():
    saved = [{"code": 5, "text": "tiện"}, {"code": 2, "text": "GIÁ RẺ"},
             {"code": 9, "text": "Hết hàng"}]
    m = merge_ft_codes(_df().FT1, saved)
    assert [(e["code"], e["text"], e["count"], e["is_new"]) for e in m] == [
        (5, "tiện", 1, False), (2, "GIÁ RẺ", 2, False),
        (9, "Hết hàng", 0, False), (10, "Ngon", 3, True)]
    codes = ft_code_series(_df().FT1, m)
    assert codes.tolist()[:5] == [10, 10, 2, 10, 2]
    assert pd.isna(codes.iloc[5])


# ── render plan ───────────────────────────────────────────────────────────────

def test_plan_grouped_codes_not_repeated_new_at_end_zero_dropped():
    saved = [{"code": 1, "text": "Ngon"}, {"code": 2, "text": "Giá rẻ"},
             {"code": 3, "text": "Hết hàng"}]
    m = merge_ft_codes(_df().FT1, saved)        # Tiện → code 4 (new)
    cfg = [{"code": 2}, {"label": "Tích cực", "codes": [1, 3], "type": "combine"},
           {"code": 1}, {"code": 3}]
    assert ft_render_plan(cfg, m) == [
        ("code", "2"), ("group", "Tích cực", ["1"], "combine"), ("code", "4")]


# ── compute_table ─────────────────────────────────────────────────────────────

def test_table_case_insensitive_rows():
    blk = _run(_df(), {"question": "FT1", "stats": ["base", "percent"]})
    rows = [(r.label, r.counts) for r in blk.rows]
    assert rows[0] == ("Base", {0: 6, 1: 3, 2: 3})
    assert rows[1:] == [("Ngon", {0: 3, 1: 2, 2: 1}),
                        ("Giá rẻ", {0: 2, 1: 1, 2: 1}),
                        ("Tiện", {0: 1, 1: 0, 2: 1})]


def test_table_netted_and_combine():
    stub = {"question": "FT1", "stats": ["base", "percent"],
            "ft_codes": [{"code": 1, "text": "Ngon"}, {"code": 2, "text": "Giá rẻ"}],
            "choices": [{"label": "Net", "codes": [1, 2], "type": "netted"}]}
    blk = _run(_df(), stub)
    rows = [(r.label, r.row_type, r.counts[0]) for r in blk.rows[1:]]
    assert rows == [("Net", "group", 5), ("Ngon", "percent", 3),
                    ("Giá rẻ", "percent", 2), ("Tiện", "percent", 1)]
    assert blk.rows[1].values[0] == pytest.approx(5 / 6)

    stub["choices"] = [{"label": "Gộp", "codes": [1, 2], "type": "combine"}]
    rows = [(r.label, r.counts[0]) for r in _run(_df(), stub).rows[1:]]
    assert rows == [("Gộp", 5), ("Tiện", 1)]


def test_table_does_not_mutate_input_df():
    df = _df()
    _run(df, {"question": "FT1", "stats": ["percent"]})
    assert list(df.columns) == ["G", "FT1"]


# ── "Other (specify)" verbatims as sub-rows of an SA/MA code ─────────────────

OMETA = {
    "S1": {"label": "S1", "answer_type": "SA", "rawdata_columns": ["S1"],
           "other_choice_codes": ["9"], "rawdata_other_columns": ["S1_o9"],
           "choices_i18n": {"1": {"en": "A"}, "9": {"en": "Other"}}},
    "M1": {"label": "M1", "answer_type": "MA", "rawdata_columns": ["M1_1", "M1_9"],
           "other_choice_codes": ["9"], "rawdata_other_columns": ["M1_o9"],
           "choices_i18n": {"1": {"en": "A"}, "9": {"en": "Other"}}},
    "G": META["G"],
}


def _odf():
    return pd.DataFrame({
        "G":     [1, 1, 1, 2, 2, 2],
        "S1":    [9, 9, 1, 9, 9, 1],
        "S1_o9": ["Oreo |", "oreo", "stray", "Cosy", None, None],
        "M1_1":  [1, 0, 1, 0, 1, 1],
        "M1_9":  [1, 1, 0, 1, 0, 0],
        "M1_o9": ["Oreo", "Cosy", "stray", "cosy", None, None],
    })


def _orun(df, stub):
    return compute_table([stub], _cols(df), df, {}, {"enabled": False},
                         q_pos_to_meta=OMETA, col_map={k: k for k in OMETA})[0]


def _tab(block):
    return [(r.label, r.code, [r.counts[i] for i in range(3)]) for r in block.rows]


def test_other_off_by_default():
    labels = [r.label for r in _orun(_odf(), {"question": "S1"}).rows]
    assert not any(str(l).startswith("-") for l in labels)


def test_other_sa_subrows_under_other_code():
    rows = _tab(_orun(_odf(), {"question": "S1", "other_ft": {"9": {}}}))
    assert rows[1][1] == "1" and rows[2][1] == "9"
    # verbatims right under code 9; "stray" (code 1 picked) excluded; % on question base
    assert rows[3:] == [("- Oreo", None, [2, 2, 0]), ("- Cosy", None, [1, 0, 1])]


def test_other_ma_netted_group_and_new_at_end():
    stub = {"question": "M1", "other_ft": {"9": {
        "ft_codes": [{"code": 1, "text": "Cosy"}],
        "choices": [{"label": "Brands", "codes": [1], "type": "netted"}]}}}
    blk = _orun(_odf(), stub)
    rows = _tab(blk)
    i9 = [r[1] for r in rows].index("9")
    assert rows[i9 + 1:] == [("- Brands", None, [2, 1, 1]),
                             ("-- Cosy", None, [2, 1, 1]),
                             ("- Oreo", None, [1, 1, 0])]
    base = blk.rows[0]
    assert blk.rows[i9 + 2].values[0] == pytest.approx(2 / base.counts[0])


def test_other_pooled_codes_under_group_row():
    df = pd.DataFrame({
        "G":    [1, 1, 2, 2],
        "M1_1": [1, 1, 1, 0],
        "M1_9": [1, 1, 0, 1],
        "M1_o1": ["Sting", "Red bull", "stray", None],
        "M1_o9": ["red bull", "Sting", None, "Sting"],
    })
    meta = {**OMETA, "M1": {**OMETA["M1"], "other_choice_codes": ["1", "9"],
                            "rawdata_other_columns": ["M1_o1", "M1_o9"]}}
    stub = {"question": "M1",
            "choices": [{"label": "Any", "codes": [1, 9], "type": "combine"}],
            "other_ft": {"1,9": {}, "1": {}}}
    blk = compute_table([stub], _cols(df), df, {}, {"enabled": False},
                        q_pos_to_meta=meta, col_map={k: k for k in meta})[0]
    rows = _tab(blk)
    i1 = [r[1] for r in rows].index("1")
    # code 1 alone: only its own column
    assert rows[i1 + 1:i1 + 4] == [("- Red bull", None, [1, 1, 0]), ("- Sting", None, [1, 1, 0]),
                                   ("- stray", None, [1, 0, 1])]
    ig = [r[0] for r in rows].index("Any")
    # pooled: respondent 1 wrote Sting + red bull, respondent 2 Red bull + Sting, respondent 4 Sting
    # tie in variant → first seen ("red bull", respondent 1 column o9)
    assert rows[ig + 1:ig + 4] == [("- Sting", None, [3, 2, 1]), ("- red bull", None, [2, 2, 0]),
                                   ("- stray", None, [1, 0, 1])]


def test_key_ignores_whitespace_and_aliases_old_saved_codes():
    assert norm_key("Red bull") == norm_key("Redbull") == norm_key(" RED  BULL ") == "redbull"
    vals = ["Redbull", "Red bull", "Redbull", "Sting"]
    # saved under the old rule: "Red bull" (2) and "Redbull" (5) were separate codes
    saved = [{"code": 2, "text": "Red bull"}, {"code": 5, "text": "Redbull"}]
    m = merge_ft_codes(vals, saved)
    assert [(e["code"], e["count"], e.get("aliases")) for e in m] == [(2, 3, [5]), (6, 1, None)]
    plan = ft_render_plan([{"label": "RB", "codes": [5], "type": "combine"}], m)
    assert plan == [("group", "RB", ["2"], "combine"), ("code", "6")]
