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
    assert norm_key(nfd) == norm_key("  GIÁ   RẺ ") == "giá rẻ"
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
