"""Stub utilities: quantile stats, formula rows, per-stub filter, hide-zero,
Content sheet — synthetic data only."""
import numpy as np
import pandas as pd
import pytest

from surveyflow.steps.table.banner_builder import BannerColumn
from surveyflow.steps.table.table_generator import (
    WEIGHT_COL, _safe_arith, _wquantile, compute_table,
)
from surveyflow.steps.table.table_step import (
    TableStep, _drop_empty_columns, _drop_zero_rows,
)

META = {
    "Q1": {"label": "Q1", "answer_type": "SA", "rawdata_columns": ["Q1"],
           "choices_i18n": {str(c): {"en": f"c{c}"} for c in range(1, 6)}},
    "Q5": {"label": "Q5", "answer_type": "MA", "rawdata_columns": ["Q5_1", "Q5_2", "Q5_3"],
           "choices_i18n": {"1": {"en": "a"}, "2": {"en": "b"}, "3": {"en": "c"}}},
    "AGE": {"label": "AGE", "answer_type": "NUM", "rawdata_columns": ["AGE"],
            "choices_i18n": {}},
    "G": {"label": "G", "answer_type": "SA", "rawdata_columns": ["G"],
          "choices_i18n": {"1": {"en": "m"}, "2": {"en": "f"}}},
}


def _df():
    return pd.DataFrame({
        "G":    [1, 1, 1, 2, 2, 2],
        "Q1":   [5, 4, 1, 5, 2, 1],
        "Q5_1": [1, 0, 1, 1, 0, 0],
        "Q5_2": [0, 0, 1, 1, 0, 0],
        "Q5_3": [0, 0, 0, 0, 0, 0],
        "AGE":  [20, 30, 40, 50, 60, 70],
    })


def _cols(df):
    return [
        BannerColumn(group_label="Total", subgroup_label="Total", letter="",
                     mask=pd.Series(True, index=df.index), is_total=True),
        BannerColumn(group_label="G", subgroup_label="m", letter="A", mask=df.G == 1),
        BannerColumn(group_label="G", subgroup_label="f", letter="B", mask=df.G == 2),
    ]


def _run(df, stubs, sig=None):
    return compute_table(stubs, _cols(df), df, {}, sig or {"enabled": False},
                         q_pos_to_meta=META, col_map={k: k for k in META})


def _rows(block):
    return {r.label: r for r in block.rows}


# ── quantiles ─────────────────────────────────────────────────────────────────

def test_quantiles_unweighted_match_numpy():
    df = _df()
    rows = _rows(_run(df, [{"question": "AGE", "stats": ["base", "median", "q1", "q3"]}])[0])
    assert rows["Median"].values[0] == pytest.approx(np.quantile(df.AGE, .5))
    assert rows["Q1 (25%)"].values[0] == pytest.approx(np.quantile(df.AGE, .25))
    assert rows["Q3 (75%)"].values[1] == pytest.approx(np.quantile([20, 30, 40], .75))
    order = [r.label for r in _run(df, [{"question": "AGE",
             "stats": ["max", "median", "min", "mean"]}])[0].rows]
    assert order == ["Mean", "Min", "Median", "Max"]


def test_weighted_quantile():
    df = pd.DataFrame({"x": [1.0, 2.0, 3.0, 4.0]})
    assert _wquantile(df.x, df.assign(**{WEIGHT_COL: 1.0}), .5) == pytest.approx(2.5)
    # equal weights of any size == unweighted
    rng = np.random.default_rng(3)
    x = pd.Series(rng.normal(size=37))
    for q in (.25, .5, .75):
        assert _wquantile(x, pd.DataFrame({WEIGHT_COL: np.full(37, 2.7)}), q) \
            == pytest.approx(np.quantile(x, q))
    # weights rescaled to sum n=4: [2/3, 2/3, 2/3, 2] → cum [.67, 1.33, 2, 4];
    # h = 1.5 → value at index 1 (=2) and 2 (=4) → 3.0
    w = df.assign(**{WEIGHT_COL: [1.0, 1.0, 1.0, 3.0]})
    assert _wquantile(df.x, w, .5) == pytest.approx(3.0)
    w10 = df.assign(**{WEIGHT_COL: [10.0, 10.0, 10.0, 30.0]})
    assert _wquantile(df.x, w10, .5) == pytest.approx(3.0)      # scale-free
    # zero weight ignored
    z = df.assign(**{WEIGHT_COL: [0.0, 1.0, 1.0, 1.0]})
    assert _wquantile(df.x, z, .5) == pytest.approx(3.0)


# ── formula rows ──────────────────────────────────────────────────────────────

def test_formula_t2b_minus_b2b():
    stub = {"question": "Q1", "stats": ["base", "percent"], "choices": [
        {"label": "T2B", "codes": [4, 5], "type": "combine"},
        {"label": "B2B", "codes": [1, 2], "type": "combine"},
        {"label": "Net", "formula": "[T2B] - [B2B]"},
        {"label": "Ratio", "formula": "[T2B] / ([B2B] + [c5])"},
    ]}
    rows = _rows(_run(_df(), [stub])[0])
    assert rows["Net"].row_type == "calc"
    assert rows["Net"].values[0] == pytest.approx(3 / 6 - 3 / 6)
    assert rows["Net"].values[1] == pytest.approx(2 / 3 - 1 / 3)
    assert rows["Net"].counts[1] == pytest.approx(1)
    # [c5] refers to the row labelled "c5" (code 5)
    assert rows["Ratio"].values[0] == pytest.approx((3 / 6) / (3 / 6 + 2 / 6))


def test_formula_by_code_and_errors():
    stub = {"question": "Q1", "stats": ["percent"],
            "choices": [{"label": "d", "formula": "[5] - [1]"}]}
    rows = _rows(_run(_df(), [stub])[0])
    assert rows["d"].values[0] == pytest.approx(0.0)
    with pytest.raises(ValueError, match="no row"):
        _run(_df(), [{"question": "Q1", "stats": ["percent"],
                      "choices": [{"label": "x", "formula": "[Nope]"}]}])
    with pytest.raises(ValueError):
        _safe_arith("__import__('os')")
    assert _safe_arith("1/0") == 0.0


# ── per-stub filter ───────────────────────────────────────────────────────────

def test_stub_filter_restricts_base():
    df = _df()
    stub = {"question": "Q1", "stats": ["base", "percent"],
            "filter": {"question": "Q5", "codes": [1]}, "filter_label": "Chose a"}
    blk = _run(df, [stub, {"question": "Q1", "stats": ["base"]}])
    rows = _rows(blk[0])
    assert rows["Base"].counts == {0: 3, 1: 2, 2: 1}
    assert rows["c5"].values[0] == pytest.approx(2 / 3)
    assert blk[0].question_label.endswith("(Base: Chose a)")
    assert _rows(blk[1])["Base"].counts[0] == 6          # next entry unfiltered


# ── hide zero ─────────────────────────────────────────────────────────────────

def test_hide_zero_rows_and_cols():
    df = _df()
    blocks = _drop_zero_rows(_run(df, [{"question": "Q5", "stats": ["base", "percent"]},
                                       {"question": "Q1", "stats": ["base", "percent"]}]))
    assert "c" not in _rows(blocks[0]) and "a" in _rows(blocks[0])
    assert "c3" not in _rows(blocks[1]) and "Base" in _rows(blocks[1])
    cols = _cols(df) + [BannerColumn(group_label="G", subgroup_label="none", letter="C",
                                     mask=pd.Series(False, index=df.index))]
    kept = _drop_empty_columns(cols, df)
    assert [c.subgroup_label for c in kept] == ["Total", "m", "f"]


# ── xlsx: Content sheet + new rows ───────────────────────────────────────────

def test_render_xlsx_content_sheet(tmp_path):
    df = _df()
    cfg = {"title": "T", "sub_title": "Main", "tables": [
        {"sheet": "Count", "cell_content": "count"},
        {"sheet": "Pct", "cell_content": "percentage"}]}
    blocks = _run(df, [
        {"question": "Q1", "stats": ["base", "percent"], "choices": [
            {"label": "T2B", "codes": [4, 5]}, {"label": "Net", "formula": "[T2B] - [c1]"}]},
        {"question": "AGE", "stats": ["base", "median", "max"]},
    ])
    ctx = {"output_dir": str(tmp_path),
           "_table_computed": [{"orig_idx": 0, "cfg": cfg, "banner_cols": _cols(df), "blocks": blocks}]}
    TableStep().render_xlsx(ctx)
    from openpyxl import load_workbook
    wb = load_workbook(ctx["datatable_path"])
    assert wb.sheetnames[0] == "Content"
    links = [c.hyperlink.location if c.hyperlink.location else c.hyperlink.target
             for row in wb["Content"].iter_rows() for c in row if c.hyperlink]
    assert any("Main - Count" in (l or "") for l in links)
    cnt = wb["Main - Count"]
    vals = {cnt.cell(r, 4).value: cnt.cell(r, 5).value for r in range(1, cnt.max_row + 1)}
    assert vals["Max"] == 70                       # stat, not a count, on Count sheet
    assert vals["Median"] == pytest.approx(45)

    cfg2 = dict(cfg, content_sheet=False)
    ctx["_table_computed"][0]["cfg"] = cfg2
    TableStep().render_xlsx(ctx)
    assert "Content" not in load_workbook(ctx["datatable_path"]).sheetnames
