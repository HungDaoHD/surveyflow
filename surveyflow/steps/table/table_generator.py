"""Compute cross-tabulation blocks for the data table."""
from __future__ import annotations

import contextlib
import contextvars
from dataclasses import dataclass, field
import logging
import re
import warnings
import numpy as np
import pandas as pd
from scipy import stats as _scipy_stats

logger = logging.getLogger(__name__)

from surveyflow.steps.table.banner_builder import BannerColumn, _ma_col_map
from surveyflow.steps.table.sig_test import (
    SigOptions, indicator_sampler, ma_union_sampler, run_sig, value_sampler,
)

CODEABLE_TYPES  = {"SA", "MA", "ranking"}
MATRIX_TYPES    = {"Matrix_SA", "Matrix_MA", "Matrix_NUM"}

_SUB_Q_RE = re.compile(r'^(.+?)_r(\d+)$', re.IGNORECASE)

STAT_LABELS: dict[str, str] = {
    "base": "Base",
    "nps":  "NPS",
    "mean": "Mean",
    "std":  "Std",
    "se":   "Standard Error",
    "min":  "Min",
    "max":  "Max",
    "q1":     "Q1 (25%)",
    "median": "Median",
    "q3":     "Q3 (75%)",
}
DESC_STATS = ("mean", "std", "se", "min", "q1", "median", "q3", "max")

# T2B/B2B are no longer distinct stat keywords -- they're defined as regular
# "codes"-array group entries in a stub entry's "choices" (label "T2B"/"B2B",
# "type": "combine"), rendered automatically whenever "percent" runs (see
# _render_unified_choices_rows). Any stub entry still using the legacy
# "stats": ["t2b", "b2b"] + "t2b_codes"/"b2b_codes" keys is silently ignored --
# those keywords are unrecognized and produce no row (no error either).
DEFAULT_STATS_ORDER = ["base", "percent", "nps", "mean", "std", "se",
                       "min", "q1", "median", "q3", "max"]

NUMERIC_TYPES = {"SA", "NUM", "multiplenumber"}


def _is_unified_choices(choices_cfg: list[dict]) -> bool:
    """Return True when the 'choices' array contains at least one group entry
    (identified by the presence of a ``"codes"`` key with a list value).

    When True the renderer iterates the array in order, treating entries with
    ``"codes"`` as group summaries and entries with ``"code"`` as individual
    rows.  When False the legacy ``groups`` + individual-``choices`` paths are used.
    """
    return any(("codes" in e and isinstance(e.get("codes"), list)) or "formula" in e
               for e in choices_cfg)


def _extract_factors_from_choices(choices_cfg: list[dict]) -> dict[str, float]:
    """Build a factor map {code_str: factor} from per-choice ``"factor"`` fields.

    This is the ONLY supported way to configure a mean factor -- the legacy
    top-level ``"factors"`` / ``"mean_factor"`` dict fallbacks were removed
    (they were a common source of silent mean=0.0 bugs: it was too easy to
    write a plausible-looking but unrecognized key, e.g. a bare singular
    ``"factor"``, and get no error at all). Returns an empty dict when no
    choices carry a ``"factor"`` key.
    """
    return {
        str(e["code"]): float(e["factor"])
        for e in choices_cfg
        if "code" in e and "factor" in e
    }


def _render_unified_choices_rows(
    choices_cfg: list[dict],
    sorted_codes: list[str],
    avail_codes: "set[str]",
    pct_row_fn: "Any",
    grp_row_fn: "Any",
) -> "list[StubRow]":
    """Render percent rows for a unified choices config.

    Rules:
    1. ALL individual codes from ``sorted_codes`` are shown first, in sorted
       order — EXCEPT those marked ``"hidden": true`` via a ``"code"`` entry.
    2. Group entries (``"codes"`` plural) appear after all individual codes,
       in the order they are listed in ``choices_cfg``.
       - ``"type": "netted"`` → group summary row + sub-codes indented below.
       - Any other type (default ``"combine"``) → group summary row only.
    3. ``"code"`` (singular) entries carry metadata only (``factor``, ``hidden``);
       they do NOT change the display position of individual codes.
    """
    hidden_codes: set[str] = {
        str(e["code"]) for e in choices_cfg
        if "code" in e and e.get("hidden", False)
    }

    result: list[StubRow] = []

    # 1. All individual codes in sorted order, skip hidden
    for code in sorted_codes:
        if code not in hidden_codes:
            result.append(pct_row_fn(code))

    # 2. Group and formula entries in choices_cfg order
    formulas: list[tuple[int, dict]] = []
    for entry in choices_cfg:
        if entry.get("hidden", False):
            continue
        if "formula" in entry:
            formulas.append((len(result), entry))
            result.append(None)          # placeholder, filled below
            continue
        if "codes" not in entry:
            continue
        gc = [str(c) for c in entry.get("codes", []) if str(c) in avail_codes]
        if not gc:
            continue
        result.append(grp_row_fn(gc, entry["label"]))
        if entry.get("type", "combine") == "netted":
            for c in gc:
                result.append(pct_row_fn(c))

    # 3. Formula rows — may reference any code/group row of the block and any
    #    earlier formula row, wherever they are listed.
    if formulas:
        by_label: dict = {}
        by_code: dict = {}
        for r in result:
            if r is not None:
                by_label.setdefault(r.label, r)
                if r.code is not None:
                    by_code.setdefault(str(r.code), r)
        for pos, entry in formulas:
            row = _formula_row(entry, by_label, by_code)
            result[pos] = row
            by_label.setdefault(row.label, row)
        result = [r for r in result if r is not None]

    return result


def _resolve_display_codes(all_codes: list[str], sc_choices: list[dict]) -> list[str]:
    """Return codes in display order, with hidden codes excluded.

    Parameters
    ----------
    all_codes
        All available code strings, pre-sorted in default display order.
    sc_choices
        Optional list of ``{"code": int | str, "hidden"?: bool}`` from the stub
        config's ``"choices"`` key.  When empty / absent → return *all_codes*
        unchanged (default sort, all visible).

    Codes listed in *sc_choices* are placed first (in listed order); codes not
    mentioned are appended at the end in their original default order.
    Hidden codes (``"hidden": true``) are excluded from the result entirely.
    """
    if not sc_choices:
        return list(all_codes)
    code_set = set(all_codes)
    ordered: list[str] = []
    seen: set[str] = set()
    for entry in sc_choices:
        code = str(entry.get("code", ""))
        if code not in code_set:
            continue
        seen.add(code)
        if not entry.get("hidden", False):
            ordered.append(code)
    # Append codes not mentioned in sc_choices (at end, in default order)
    ordered += [c for c in all_codes if c not in seen]
    return ordered


def _quantile_num_groups(values: pd.Series, n_quantiles: int) -> list[tuple[list[str], str]]:
    """Split a NUM question's raw values into ``n_quantiles`` bins with ~equal
    respondent counts each (unlike equal-width bins, which can leave most
    bins empty for skewed data like income/spending — see group_numeric.py's
    ``--width`` mode for that case instead).

    Cut points come from ``values`` as a whole (the question's overall/total
    distribution) so every banner column is counted against the SAME bin
    boundaries — matches how T2B/B2B/NPS group codes are fixed once from the
    scale definition, not recomputed per banner column.

    Returns ``[(member_value_strings, label), ...]`` — one entry per
    non-empty bin, real min/max of the values actually inside used for the
    label (not pandas' interval edges, which can carry float noise), largest
    bin last shown as "X+" (matches group_numeric.py's equal-width labels).
    """
    if n_quantiles < 2 or len(values) == 0:
        return []
    is_int = bool((values == values.round()).all())
    try:
        cats = pd.qcut(values, q=n_quantiles, duplicates="drop")
    except ValueError:
        return []

    intervals = sorted(cats.cat.categories, key=lambda iv: iv.left)
    groups: list[tuple[list[str], str]] = []
    for i, interval in enumerate(intervals):
        members = sorted(values[cats == interval].unique())
        if not members:
            continue
        lo, hi = members[0], members[-1]
        is_last = i == len(intervals) - 1
        if is_last:
            label = f"{int(lo) if is_int else lo:g}+"
        else:
            label = (f"{int(lo)}-{int(hi)}" if is_int else f"{lo:g}-{hi:g}")
        codes = [str(int(v)) if is_int else str(v) for v in members]
        groups.append((codes, label))
    return groups


# ── Data structures ────────────────────────────────────────────────────────────
# Values and sig_marks are keyed by column INDEX (int) for uniqueness,
# because letters reset to A in every banner group.

def _count_out(v) -> "int | float":
    """int for real counts, 2-decimal float for weighted counts."""
    v = float(v)
    return int(v) if v.is_integer() else round(v, 2)


@dataclass
class StubRow:
    label: str
    row_type: str
    counts: dict[int, int]          # col_index → raw count
    values: dict[int, float]        # col_index → proportion or stat value
    sig_marks: dict[int, str] = field(default_factory=dict)  # col_index → "BC" / "a"
    code: str | None = None         # numeric code for percent rows; None for stat rows

    def to_dict(self) -> dict:
        # Use ordered arrays (index 0..N-1) instead of dicts to eliminate
        # repeated string keys and reduce JSON file size by ~60-70%.
        n   = max((k + 1 for k in self.values), default=0)
        sig = [self.sig_marks.get(i, "") for i in range(n)]
        out: dict = {
            "label":    self.label,
            "row_type": self.row_type,
            "code":     self.code,
            "values":   [round(float(self.values.get(i, 0.0)), 4) for i in range(n)],
            "counts":   [_count_out(self.counts.get(i, 0)) for i in range(n)],
        }
        if any(sig):
            out["sig_marks"] = sig
        return out


@dataclass
class StubBlock:
    question_code: str
    question_label: str
    answer_type: str
    rows: list[StubRow]

    def to_dict(self) -> dict:
        return {
            "type":        "stub",
            "question":    self.question_code,
            "label":       self.question_label,
            "answer_type": self.answer_type,
            "rows":        [r.to_dict() for r in self.rows],
        }


@dataclass
class RowGroupBlock:
    """A section grouped by matrix rows (e.g. brands), each containing sub-blocks per question."""
    row_label: str              # e.g. "1. Castrol"
    row_code:  str              # e.g. "1"
    sub_blocks: list[StubBlock]

    def to_dict(self) -> dict:
        return {
            "type":       "row_group",
            "row_label":  self.row_label,
            "row_code":   self.row_code,
            "sub_blocks": [b.to_dict() for b in self.sub_blocks],
        }


@dataclass
class RankingBlock:
    """Ranking question — one section per question, sub_blocks per rank position or flat.

    mode = "rank_dist"  → sub_blocks[0] = Rank 1, sub_blocks[1] = Rank 2, …
    mode = "any_rank"   → sub_blocks[0] = flat MA-style (choice ranked at any position)
    """
    question_code:  str
    question_label: str
    answer_type:    str               # always "ranking"
    mode:           str               # "rank_dist" | "any_rank"
    sub_blocks:     list[StubBlock]

    def to_dict(self) -> dict:
        return {
            "type":        "ranking",
            "question":    self.question_code,
            "label":       self.question_label,
            "answer_type": self.answer_type,
            "mode":        self.mode,
            "sub_blocks":  [b.to_dict() for b in self.sub_blocks],
        }


# ── Weighting ──────────────────────────────────────────────────────────────────
# A weighted table carries its respondent weights in the hidden df column
# WEIGHT_COL (attached by TableStep from datatable.json "weight"). Every count
# helper below sums that column instead of counting rows, and every mean /
# std / se uses the weighted formulas — so the whole engine is weighted just by
# the column being present. _unweighted() switches it off temporarily (used for
# the "Unweighted base" row, i.e. the real number of respondents).

WEIGHT_COL = "__sf_weight__"
_FORCE_UNWEIGHTED: contextvars.ContextVar = contextvars.ContextVar(
    "surveyflow_force_unweighted", default=False)


def _weights(sub: pd.DataFrame) -> "pd.Series | None":
    """Weights of *sub*'s rows, or None for an unweighted table."""
    if _FORCE_UNWEIGHTED.get() or WEIGHT_COL not in sub.columns:
        return None
    return sub[WEIGHT_COL]


def _is_weighted(df: pd.DataFrame) -> bool:
    return WEIGHT_COL in df.columns


@contextlib.contextmanager
def _unweighted():
    tok = _FORCE_UNWEIGHTED.set(True)
    try:
        yield
    finally:
        _FORCE_UNWEIGHTED.reset(tok)


def _wsum(sub: pd.DataFrame, cond: pd.Series) -> "int | float":
    """Number of rows where *cond* is True — or their weight sum when weighted."""
    if len(cond) == 0:
        return 0
    cond = cond.fillna(False).astype(bool)
    w = _weights(sub)
    if w is None:
        return int(cond.sum())
    return float(w[cond].sum())


def _wdesc(x: pd.Series, sub: pd.DataFrame) -> "tuple[float, float, float]":
    """(mean, std, standard error) of the numeric values *x* (index aligned to
    *sub*; NaN dropped). Weighted: mean = Σwx/Σw, std = √(Σw(x-m)²/Σw · n/(n-1)),
    SE by Taylor linearization √(n/(n-1) · Σw²(x-m)²) / Σw — all reduce to the
    usual sample formulas when every weight is 1."""
    x = pd.to_numeric(x, errors="coerce").dropna()
    n = len(x)
    if n == 0:
        return 0.0, 0.0, 0.0
    w = _weights(sub)
    if w is None:
        m = float(x.mean())
        sd = float(x.std(ddof=1)) if n > 1 else 0.0
        return m, sd, sd / np.sqrt(n)
    ww = w.loc[x.index].to_numpy(dtype=float)
    xv = x.to_numpy(dtype=float)
    sw = ww.sum()
    if sw <= 0:
        return 0.0, 0.0, 0.0
    m = float((ww * xv).sum() / sw)
    if n < 2:
        return m, 0.0, 0.0
    sd = float(np.sqrt((ww * (xv - m) ** 2).sum() / sw * n / (n - 1)))
    se = float(np.sqrt(n / (n - 1) * ((ww ** 2) * (xv - m) ** 2).sum()) / sw)
    return m, sd, se


_QUANTILE_STATS = {"q1": 0.25, "median": 0.5, "q3": 0.75}


def _wquantile(x: pd.Series, sub: pd.DataFrame, q: float) -> float:
    """Quantile of *x* (index aligned to *sub*; NaN dropped).

    Unweighted: linear interpolation between order statistics (numpy/pandas
    default, = Excel QUARTILE.INC). Weighted: weights are rescaled to sum to
    n (so the result does not depend on the weight scale), each value then
    occupies a stretch of length w_k on the sorted "expanded" axis, and the
    same rule is applied at position h = q·(n-1): x at floor(h) and ceil(h),
    linearly interpolated. With every weight equal this is exactly the
    unweighted rule. Zero-weight respondents are ignored."""
    x = pd.to_numeric(x, errors="coerce").dropna()
    if len(x) == 0:
        return 0.0
    w = _weights(sub)
    v = x.to_numpy(dtype=float)
    if w is None:
        return float(np.quantile(v, q))
    ww = w.loc[x.index].to_numpy(dtype=float)
    keep = ww > 0
    v, ww = v[keep], ww[keep]
    if len(v) == 0:
        return 0.0
    order = np.argsort(v, kind="stable")
    v, ww = v[order], ww[order]
    if len(v) == 1:
        return float(v[0])
    n = len(v)
    cum = np.cumsum(ww * (n / ww.sum()))

    def _at(t: float) -> float:          # value at expanded index t (0-based)
        k = int(np.searchsorted(cum, t, side="right"))
        return float(v[min(k, n - 1)])

    h = q * (n - 1)
    lo = np.floor(h)
    x_lo, x_hi = _at(lo), _at(np.ceil(h))
    return x_lo + (h - lo) * (x_hi - x_lo)


def _desc_stat(stat: str, x: pd.Series, sub: pd.DataFrame) -> float:
    """One descriptive stat (mean/std/se/min/max/median/q1/q3) of *x*, rounded
    to 2 decimals; weighted when *sub* carries weights (min/max stay real)."""
    x = pd.to_numeric(x, errors="coerce").dropna()
    if len(x) == 0:
        return 0.0
    if stat in _QUANTILE_STATS:
        return round(_wquantile(x, sub, _QUANTILE_STATS[stat]), 2)
    if stat == "min":
        return round(float(x.min()), 2)
    if stat == "max":
        return round(float(x.max()), 2)
    m, sd, se = _wdesc(x, sub)
    return round({"mean": m, "std": sd, "se": se}[stat], 2)


# ── Formula rows ("formula" entries in a stub's "choices") ─────────────────────

_FORMULA_REF = re.compile(r"\[([^\[\]]+)\]")


def _safe_arith(expr: str) -> float:
    """Evaluate +, -, *, / and parentheses on numbers only (no names, calls or
    attributes). Division by zero → 0."""
    import ast
    import operator as op
    ops = {ast.Add: op.add, ast.Sub: op.sub, ast.Mult: op.mul, ast.Div: op.truediv}

    def ev(node):
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.USub, ast.UAdd)):
            v = ev(node.operand)
            return -v if isinstance(node.op, ast.USub) else v
        if isinstance(node, ast.BinOp) and type(node.op) in ops:
            a, b = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Div) and b == 0:
                return 0.0
            return ops[type(node.op)](a, b)
        raise ValueError("only numbers, + - * / and parentheses are allowed")

    return float(ev(ast.parse(expr, mode="eval")))


def _formula_row(entry: dict, by_label: dict, by_code: dict) -> "StubRow":
    """Row computed from other rows of the same block, e.g.
    ``{"label": "T2B - B2B", "formula": "[T2B] - [B2B]"}``. ``[x]`` refers to a
    row by its label (first match) or, failing that, by its choice code; the
    formula is applied per banner column to the percentages (values) and,
    separately, to the counts."""
    formula = str(entry["formula"])
    refs = _FORMULA_REF.findall(formula)
    rows = {}
    for ref in refs:
        key = ref.strip()
        row = by_label.get(key) or by_code.get(key)
        if row is None:
            raise ValueError(
                f"formula '{formula}' ({entry.get('label', '')}): no row labelled or coded "
                f"'{key}' in this block. Available labels: {list(by_label)[:20]}")
        rows[ref] = row
    cols = sorted({i for r in rows.values() for i in r.values}) or [0]

    def _calc(i: int, attr: str) -> float:
        expr = _FORMULA_REF.sub(
            lambda m: f"({float(getattr(rows[m.group(1)], attr).get(i, 0.0))!r})", formula)
        try:
            return _safe_arith(expr)
        except (SyntaxError, ValueError) as e:
            raise ValueError(f"formula '{formula}': {e}") from None

    return StubRow(
        label=str(entry.get("label", formula)), row_type="calc",
        counts={i: _calc(i, "counts") for i in cols},
        values={i: _calc(i, "values") for i in cols},
    )


class _Bases(dict):
    """{banner_idx: base} (weighted when the table is weighted) plus
    ``.unweighted`` — the real respondent counts for the "Unweighted base" row."""
    unweighted: dict


def _bases(fn, idxs, df: pd.DataFrame) -> _Bases:
    b = _Bases({i: fn(i) for i in idxs})
    if _is_weighted(df):
        with _unweighted():
            b.unweighted = {i: fn(i) for i in idxs}
    else:
        b.unweighted = dict(b)
    return b


def _base_rows(bases: dict, df: pd.DataFrame) -> "list[StubRow]":
    """Base row(s) for a block. Unweighted table: one "Base" row. Weighted
    table: "Unweighted base" (row_type "base" — real respondents, also what
    chart_data/appendix show as N) + "Weighted base" (row_type "base_weighted")."""
    unw = getattr(bases, "unweighted", None)
    if not _is_weighted(df) or unw is None:
        return [StubRow(label="Base", row_type="base", counts=dict(bases),
                        values={i: float(v) for i, v in bases.items()})]
    return [
        StubRow(label="Unweighted base", row_type="base", counts=dict(unw),
                values={i: float(v) for i, v in unw.items()}),
        StubRow(label="Weighted base", row_type="base_weighted", counts=dict(bases),
                values={i: float(v) for i, v in bases.items()}),
    ]


# ── Significance test ──────────────────────────────────────────────────────────

def _binary_array(sub: pd.DataFrame, col: str, code: str, atype: str) -> np.ndarray:
    """Return float 0/1 array: 1 if respondent selected *code*, else 0.

    All callers now pass individual numeric columns (SA, or binary MA/ranking columns)
    so we always use numeric equality. The *atype* parameter is kept for signature
    compatibility but is no longer used for dispatch.
    """
    return (
        pd.to_numeric(sub[col], errors="coerce").fillna(-1) == int(code)
    ).astype(float).to_numpy()


def _compute_sig_marks(
    col: str,
    code: str,
    atype: str,
    df: pd.DataFrame,
    banner_cols: list[BannerColumn],
    sig_config: dict,
) -> dict[int, str]:
    """Sig marks for one code of one column (MA binary column, ranking
    position column, ...). Thin wrapper over ``sig_test.run_sig``; see that
    module for the options (levels, min_base, sig_pairs, p_adjust, sig_total).
    Base = respondents who answered *col* within each banner column."""
    return _compute_sig_for_col(col, [code], df, banner_cols, sig_config)[code]


def _compute_sig_for_col(
    col: str,
    codes: list[str],
    df: pd.DataFrame,
    banner_cols: list[BannerColumn],
    sig_config: dict,
) -> dict[str, dict[int, str]]:
    """Sig marks for every code of a single-column question (SA, Matrix_SA
    sub-question, MA binary column) in one vectorised pass.

    Returns: {code_str: {banner_idx: mark_str}}
    """
    opts = SigOptions.from_config(sig_config)
    if not opts.enabled or not codes or col not in df.columns:
        return {c: {i: "" for i in range(len(banner_cols))} for c in codes}
    sampler = indicator_sampler(df[col], [{float(c)} for c in codes], _weights(df))
    marks = run_sig(banner_cols, opts, sampler, len(codes))
    return dict(zip(codes, marks))


def _compute_sig_group(
    col: str,
    group_codes: list[str],
    df: pd.DataFrame,
    banner_cols: list[BannerColumn],
    sig_config: dict,
) -> dict[int, str]:
    """Sig marks for a group row (T2B/B2B/net) of a single-column SA question:
    1 = answer is any of *group_codes*."""
    opts = SigOptions.from_config(sig_config)
    if not opts.enabled or not group_codes or col not in df.columns:
        return {}
    sampler = indicator_sampler(df[col], [{float(c) for c in group_codes}], _weights(df))
    return run_sig(banner_cols, opts, sampler, 1)[0]


def _compute_sig_ma_group(
    rawdata_cols: list,
    group_codes: list[str],
    df: pd.DataFrame,
    banner_cols: list[BannerColumn],
    sig_config: dict,
) -> dict[int, str]:
    """Sig marks for a net/combine row of a binary-format MA question:
    1 = respondent selected any of *group_codes*; base = respondents with any
    non-NaN binary column (same as _base_count_ma)."""
    opts = SigOptions.from_config(sig_config)
    if not opts.enabled or not group_codes:
        return {}
    all_cols = [c for c in rawdata_cols if c in df.columns]
    cm = _ma_col_map(rawdata_cols)
    sel = [cm[c] for c in group_codes if c in cm and cm[c] in df.columns]
    if not all_cols or not sel:
        return {}
    return run_sig(banner_cols, opts, ma_union_sampler(df[all_cols], sel, _weights(df)), 1)[0]


def _compute_sig_mean(
    values: pd.Series,
    banner_cols: list[BannerColumn],
    sig_config: dict,
    df: "pd.DataFrame | None" = None,
) -> dict[int, str]:
    """Sig marks for a mean row. *values* = per-respondent score aligned to
    df (factor-mapped code for SA, raw value for NUM); NaN = not answered."""
    opts = SigOptions.from_config(sig_config)
    if not opts.enabled:
        return {}
    w = _weights(df) if df is not None else None
    return run_sig(banner_cols, opts, value_sampler(values, w), 1)[0]


def _compute_sig_paired_mode(
    codes: list[str],
    banner_cols: list["BannerColumn"],
    df: pd.DataFrame,
    col_fn,       # callable: BannerColumn -> str | None
    sig_config: dict,
) -> "dict[str, dict[int, str]]":
    """Sig test for paired-mode (banner_matrix / matrix_orientation=horizontal)
    questions: each banner column reads a *different* data column (one per
    brand), so ``method: "related"`` runs a paired t-test on respondents who
    answered both brand columns. Only columns with a single matrix_row_code
    are tested; grouped row_codes columns are skipped.
    """
    n_cols = len(banner_cols)
    opts = SigOptions.from_config(sig_config)
    if not opts.enabled or not codes:
        return {c: {i: "" for i in range(n_cols)} for c in codes}

    targets = [{float(c)} for c in codes]
    samplers: dict[int, object] = {}
    for i, bc in enumerate(banner_cols):
        if bc.is_total or bc.matrix_row_codes is not None:
            continue
        col = col_fn(bc)
        if col is None or col not in df.columns:
            continue
        samplers[i] = indicator_sampler(df[col], targets, _weights(df))

    marks = run_sig(
        banner_cols, opts,
        lambda i, mask: samplers[i](i, mask),
        len(codes),
        eligible=lambda i: i in samplers,
        paired_test=(opts.method == "related"),
    )
    return dict(zip(codes, marks))


# ── New-format helpers ─────────────────────────────────────────────────────────

def _sub_q_col(sub_meta: dict, fallback: str = "") -> str:
    """Resolve the actual DataFrame column for a matrix sub-question.
    Stored in rawdata_columns[0]; falls back to label if not set."""
    rc = sub_meta.get("rawdata_columns", [])
    return rc[0] if rc else sub_meta.get("label", fallback)


def _build_row_col_map(q_meta: dict) -> dict[str, str]:
    """Map row_index (str) → actual df column, built from sub_questions.rawdata_columns."""
    result: dict[str, str] = {}
    for sm in q_meta.get("sub_questions", {}).values():
        ri = str(sm.get("row_index", ""))
        if ri:
            rc = sm.get("rawdata_columns", [])
            result[ri] = rc[0] if rc else sm.get("label", "")
    return result


def _base_count_ma(sub: pd.DataFrame, rawdata_cols: list) -> "int | float":
    """Base for binary-format MA: rows where any binary column is non-NaN."""
    cols = [c for c in rawdata_cols if c in sub.columns]
    if not cols:
        return 0
    return _wsum(sub, sub[cols].notna().any(axis=1))


def _code_count_ma(sub: pd.DataFrame, rawdata_cols: list, code: str) -> "int | float":
    """Rows selecting *code* in binary-format MA (column == 1)."""
    col = _ma_col_map(rawdata_cols).get(code)
    if col is None or col not in sub.columns:
        return 0
    return _wsum(sub, pd.to_numeric(sub[col], errors="coerce") == 1)


def _code_count_ma_union(sub: pd.DataFrame, rawdata_cols: list, codes: list[str]) -> "int | float":
    """Respondents selecting ANY of *codes* in binary-format MA (net/combine
    rows). Counts each respondent once — summing per-code counts would count
    a respondent who picked 2 codes of the net twice."""
    cm = _ma_col_map(rawdata_cols)
    cols = [cm[c] for c in codes if c in cm and cm[c] in sub.columns]
    if not cols:
        return 0
    return _wsum(sub, (sub[cols].apply(pd.to_numeric, errors="coerce") == 1).any(axis=1))


# ── Count helpers ──────────────────────────────────────────────────────────────
# All return a respondent count, or a weight sum on weighted tables (_wsum).

def _base_count(sub: pd.DataFrame, col: str) -> "int | float":
    s_ = sub[col]
    if len(s_) == 0:
        return 0
    return _wsum(sub, s_.notna() & (s_.astype(str).str.strip() != ""))


def _code_count_sc(sub: pd.DataFrame, col: str, code: str) -> "int | float":
    return _wsum(sub, pd.to_numeric(sub[col], errors="coerce") == int(code))


def _code_counts_sc_batch(sub: pd.DataFrame, col: str, codes: list[str]) -> "dict[str, int | float]":
    """Count all SA codes in one value_counts / groupby pass."""
    if col not in sub.columns:
        return {c: 0 for c in codes}
    num = pd.to_numeric(sub[col], errors="coerce")
    w = _weights(sub)
    if w is None:
        vc = num.value_counts()
        return {code: int(vc.get(int(code), 0)) for code in codes}
    ws = w.groupby(num).sum()
    return {code: float(ws.get(int(code), 0.0)) for code in codes}


def _code_counts_ma_batch(sub: pd.DataFrame, rawdata_cols: list, codes: list[str]) -> "dict[str, int | float]":
    """Count all MA codes in one vectorized sum."""
    cm = _ma_col_map(rawdata_cols)
    result = {code: 0 for code in codes}
    pairs = [(code, cm[code]) for code in codes if code in cm and cm[code] in sub.columns]
    if not pairs:
        return result
    sel_cols = [col for _, col in pairs]
    hits = sub[sel_cols].apply(pd.to_numeric, errors="coerce").fillna(0) == 1
    w = _weights(sub)
    if w is None:
        col_sums = hits.sum()
        for code, col in pairs:
            result[code] = int(col_sums[col])
    else:
        col_sums = hits.mul(w, axis=0).sum()
        for code, col in pairs:
            result[code] = float(col_sums[col])
    return result


# ── Ranking-specific count helpers ────────────────────────────────────────────
# Ranking data format: one column per rank position (rawdata_columns[0] = Rank 1,
# rawdata_columns[1] = Rank 2, …). Each cell holds the integer choice code for
# that rank, or NaN when the respondent did not rank to that depth.

def _base_count_rank_at(sub: pd.DataFrame, rank_cols: list[str], n: int) -> "int | float":
    """Rows where the respondent gave at least *n* rank positions (col n-1 is non-NaN)."""
    if n < 1 or n > len(rank_cols):
        return 0
    col = rank_cols[n - 1]
    if col not in sub.columns:
        return 0
    return _wsum(sub, sub[col].notna())


def _code_count_rank_at(sub: pd.DataFrame, rank_cols: list[str], code: str, position: int) -> "int | float":
    """Rows where the choice at rank *position* (1-based) equals *code*."""
    if position < 1 or position > len(rank_cols):
        return 0
    col = rank_cols[position - 1]
    if col not in sub.columns:
        return 0
    return _wsum(sub, pd.to_numeric(sub[col], errors="coerce") == int(code))


def _base_count_rank_any(sub: pd.DataFrame, rank_cols: list[str]) -> "int | float":
    """Rows where the respondent ranked at least one choice (any rank column non-NaN)."""
    cols = [c for c in rank_cols if c in sub.columns]
    if not cols:
        return 0
    return _wsum(sub, sub[cols].notna().any(axis=1))


def _code_count_rank_any(sub: pd.DataFrame, rank_cols: list[str], code: str) -> "int | float":
    """Rows where *code* appears at ANY rank position."""
    cols = [c for c in rank_cols if c in sub.columns]
    if not cols:
        return 0
    v = int(code)
    return _wsum(sub, (pd.concat(
        [pd.to_numeric(sub[c], errors="coerce") for c in cols], axis=1,
    ) == v).any(axis=1))


# ── Main ───────────────────────────────────────────────────────────────────────

def _i18n(d: dict, lang: str, fallback: str = "") -> str:
    """Pick the best label from an i18n dict given a preferred language.

    Priority: lang → "en" → "vi" → first available value → fallback
    """
    if not d:
        return fallback
    val = d.get(lang)
    if val:
        return val
    for alt in ("en", "vi"):
        if alt != lang:
            val = d.get(alt)
            if val:
                return val
    return next((v for v in d.values() if v), fallback)


def _choice_label(choices_i18n: dict, code: str, lang: str = "vi") -> str:
    """Get display label for a choice code in the requested language."""
    entry = choices_i18n.get(str(code), {})
    if not entry:
        return str(code)
    return _i18n(entry, lang, str(code))


def _row_label_text(v: object, lang: str = "vi") -> str:
    if isinstance(v, dict):
        return _i18n(v, lang)
    return str(v)


def _parse_sub_q_ref(q: str, q_pos_to_meta: dict) -> dict | None:
    """Parse 'Q14_r10' syntax → return sub_question meta dict, or None if not a sub-ref.

    Rule 3: when a matrix sub-question is referenced directly (e.g. Q14_r10),
    it behaves as a regular SA/MA question using the parent's columns as choices.
    """
    m = _SUB_Q_RE.match(q)
    if not m:
        return None
    parent_label = m.group(1)
    row_code     = m.group(2)
    parent_meta  = q_pos_to_meta.get(parent_label)
    if parent_meta is None or parent_meta.get("answer_type", "") not in MATRIX_TYPES:
        return None
    for sm in parent_meta.get("sub_questions", {}).values():
        if str(sm.get("row_index", "")) == row_code:
            return sm
    return None


def _validate_row_group(items: list[dict], q_pos_to_meta: dict) -> dict:
    """Validate row_group rules 1 & 2. Returns the shared rows dict on success."""
    if not items:
        raise ValueError("row_group requires at least one item in 'items'.")

    first_rows: dict | None = None
    first_q:    str | None  = None

    for item in items:
        q      = item.get("question", "")
        q_meta = q_pos_to_meta.get(q)

        # Rule 1: all items must be matrix questions
        if q_meta is None:
            raise ValueError(f"row_group: question '{q}' not found in metadata.")
        atype = q_meta.get("answer_type", "")
        if atype not in MATRIX_TYPES:
            raise ValueError(
                f"row_group: question '{q}' has answer_type '{atype}'. "
                f"Only Matrix_SA / Matrix_MA / Matrix_NUM are allowed in row_group. "
                f"Non-matrix questions must be placed outside the row_group. "
                f"To reference a single matrix row alongside non-matrix questions, "
                f"use the '{q}_r{{row_code}}' syntax instead."
            )

        # Rule 2: all items must have identical choices_i18n.rows
        ci   = q_meta.get("choices_i18n", {})
        rows = ci.get("rows", {}) if isinstance(ci, dict) else {}
        if not rows:
            raise ValueError(
                f"row_group: question '{q}' has no choices_i18n.rows defined."
            )
        if first_rows is None:
            first_rows, first_q = rows, q
        elif rows != first_rows:
            raise ValueError(
                f"row_group: question '{q}' has different choices_i18n.rows "
                f"than '{first_q}'. All items must share identical row definitions."
            )

    return first_rows  # type: ignore[return-value]


def _compute_row_group(
    group_cfg: dict,
    banner_cols: list[BannerColumn],
    df: pd.DataFrame,
    sig_config: dict,
    q_pos_to_meta: dict,
    lang: str = "vi",
) -> list[RowGroupBlock]:
    """Compute blocks for a row_group stub entry.

    Returns one RowGroupBlock per shared row (e.g. one per brand),
    each containing one StubBlock per question item.
    """
    items      = group_cfg.get("items", [])
    shared_rows = _validate_row_group(items, q_pos_to_meta)

    # Pre-slice once per banner column for this group.
    sub_dfs: list[pd.DataFrame] = [df[bc.mask] for bc in banner_cols]
    nb = len(banner_cols)
    result: list[RowGroupBlock] = []

    for row_code, row_label_raw in shared_rows.items():
        row_label  = _row_label_text(row_label_raw, lang)
        sub_blocks: list[StubBlock] = []

        for item in items:
            q       = item["question"]
            q_meta  = q_pos_to_meta[q]
            atype   = q_meta["answer_type"]
            sub_atype = "MA" if atype == "Matrix_MA" else "SA"

            ci          = q_meta.get("choices_i18n", {})
            col_choices = ci.get("columns", {}) if isinstance(ci, dict) else {}

            # Find the sub_question for this row
            sub_meta = next(
                (sm for sm in q_meta.get("sub_questions", {}).values()
                 if str(sm.get("row_index", "")) == str(row_code)),
                None,
            )
            if sub_meta is None:
                continue

            sub_col = _sub_q_col(sub_meta, "")
            sub_raw_cols = sub_meta.get("rawdata_columns", [])
            is_sub_ma = sub_atype == "MA"
            if not is_sub_ma and (not sub_col or sub_col not in df.columns):
                continue

            item_label = (
                item.get("label")
                or _i18n(q_meta.get("question_i18n", {}), lang)
                or q
            )
            req_stats = item.get("stats", ["base", "percent"])
            rg_groups = [g for g in item.get("groups", []) if not g.get("hidden", False)]

            sub_bases = _bases(
                lambda i: (_base_count_ma(sub_dfs[i], sub_raw_cols) if is_sub_ma
                    else _base_count(sub_dfs[i], sub_col)),
                range(nb), df,
            )

            sub_rows: list[StubRow] = []
            for stat in DEFAULT_STATS_ORDER:
                if stat not in req_stats:
                    continue
                if stat == "base":
                    sub_rows.extend(_base_rows(sub_bases, df))
                elif stat == "percent" and col_choices:
                    _choices_cfg_rg = item.get("choices", [])
                    _scodes = sorted(col_choices.keys(), key=lambda x: int(x))
                    if is_sub_ma:
                        _batch = [_code_counts_ma_batch(sub_dfs[i], sub_raw_cols, _scodes) for i in range(nb)]
                    else:
                        _batch = [_code_counts_sc_batch(sub_dfs[i], sub_col, _scodes) for i in range(nb)]
                    _sa_sigs = (
                        {} if is_sub_ma
                        else _compute_sig_for_col(sub_col, _scodes, df, banner_cols, sig_config)
                    )

                    def _rg_pct_row(code: str) -> StubRow:
                        cnts_: dict[int, int]   = {i: _batch[i].get(code, 0) for i in range(nb)}
                        pcts_: dict[int, float] = {i: cnts_[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(nb)}
                        if is_sub_ma:
                            _bin = _ma_col_map(sub_raw_cols).get(code)
                            sig_ = _compute_sig_marks(_bin, "1", "SA", df, banner_cols, sig_config) if _bin else {}
                        else:
                            sig_ = _sa_sigs.get(code, {})
                        return StubRow(label=_choice_label(col_choices, code, lang), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                    def _rg_grp_row(grp_codes: list[str], label: str) -> StubRow:
                        if is_sub_ma:
                            g_cnts: dict[int, int] = {i: _code_count_ma_union(sub_dfs[i], sub_raw_cols, grp_codes) for i in range(nb)}
                            g_sig = _compute_sig_ma_group(sub_raw_cols, grp_codes, df, banner_cols, sig_config)
                        else:
                            g_cnts = {i: sum(_batch[i].get(c, 0) for c in grp_codes) for i in range(nb)}
                            g_sig = _compute_sig_group(sub_col, grp_codes, df, banner_cols, sig_config)
                        g_pcts: dict[int, float] = {i: g_cnts[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(nb)}
                        return StubRow(label=label, row_type="group", counts=g_cnts, values=g_pcts, sig_marks=g_sig)

                    if _is_unified_choices(_choices_cfg_rg):
                        sub_rows.extend(_render_unified_choices_rows(
                            _choices_cfg_rg, _scodes, set(col_choices),
                            _rg_pct_row, _rg_grp_row,
                        ))
                    else:
                        # Legacy: rg_groups first, then display_codes
                        _display_codes = _resolve_display_codes(_scodes, _choices_cfg_rg)
                        for grp in rg_groups:
                            grp_codes = [str(c) for c in grp.get("codes", []) if str(c) in col_choices]
                            if not grp_codes: continue
                            sub_rows.append(_rg_grp_row(grp_codes, grp["label"]))
                            if grp.get("type", "combine") == "netted":
                                for code in grp_codes: sub_rows.append(_rg_pct_row(code))
                        for code in _display_codes: sub_rows.append(_rg_pct_row(code))

            if sub_rows:
                sub_blocks.append(StubBlock(
                    question_code=q.upper(),
                    question_label=item_label,
                    answer_type=atype,
                    rows=sub_rows,
                ))

        if sub_blocks:
            result.append(RowGroupBlock(
                row_label=row_label,
                row_code=row_code,
                sub_blocks=sub_blocks,
            ))

    return result


def compute_table(
    stub_configs: list[dict],
    banner_cols: list[BannerColumn],
    df: pd.DataFrame,
    metadata: dict,
    sig_config: dict,
    col_map: dict[str, str] | None = None,
    q_pos_to_meta: dict[str, dict] | None = None,
    tag: str = "",
    custom_defs: dict[str, list] | None = None,
    lang: str = "vi",
) -> list[StubBlock | RowGroupBlock | RankingBlock]:
    """Compute cross-tabulation blocks.

    Parameters
    ----------
    lang
        Display language for question / choice labels (default ``"vi"``).
        Passed through to :func:`_choice_label` and :func:`_row_label_text`.
    col_map
        Maps ``q{pos}`` reference → actual df column name (label).
    q_pos_to_meta
        Maps ``q{pos}`` reference → metadata entry dict.
    custom_defs
        Reusable filter-group definitions from ``_custom_defs`` array items.
        Keys are group labels; values are lists of choice dicts
        ``{"code": int, "label": str, "filter": {...}}``.
    """

    def _resolve(q: str) -> str:
        return col_map[q] if col_map and q in col_map else q

    def _get_meta(q: str) -> dict | None:
        return q_pos_to_meta.get(q) if q_pos_to_meta else None

    def _clabel(choices: dict, code: str) -> str:
        """Language-aware choice label."""
        return _choice_label(choices, code, lang)

    def _rlabel(v: object) -> str:
        """Language-aware row label."""
        return _row_label_text(v, lang)

    def _qlabel_from_meta(q_meta: dict, fallback: str = "") -> str:
        """Language-aware question label from question_i18n."""
        qi = q_meta.get("question_i18n", {})
        return _i18n(qi, lang) or q_meta.get("label", fallback) or fallback

    def _eval_filter_stub(flt: dict) -> pd.Series:
        """Recursively evaluate a _custom_defs filter against the full df."""
        if not flt:
            return pd.Series(True, index=df.index)
        if "and" in flt:
            mask = pd.Series(True, index=df.index)
            for sub in flt["and"]:
                mask = mask & _eval_filter_stub(sub)
            return mask
        if "or" in flt:
            mask = pd.Series(False, index=df.index)
            for sub in flt["or"]:
                mask = mask | _eval_filter_stub(sub)
            return mask
        # Leaf
        q_ref  = flt.get("question", "")
        codes  = [int(c) for c in flt.get("codes", [])]
        negate = flt.get("negate", False)
        op     = flt.get("op", "any")
        col    = _resolve(q_ref)
        q_meta_f = _get_meta(q_ref)
        atype_f  = q_meta_f.get("answer_type", "") if q_meta_f else ""

        if col in df.columns:
            mask = pd.to_numeric(df[col], errors="coerce").isin(codes)
        elif atype_f == "MA":
            raw_cols_f = q_meta_f.get("rawdata_columns", []) if q_meta_f else []
            cm_f = _ma_col_map(raw_cols_f)
            sub_masks = [
                pd.to_numeric(df[cm_f[str(c)]], errors="coerce") == 1
                for c in codes if str(c) in cm_f and cm_f[str(c)] in df.columns
            ]
            if sub_masks:
                mask = sub_masks[0]
                for m in sub_masks[1:]:
                    mask = (mask & m) if op == "all" else (mask | m)
            else:
                mask = pd.Series(False, index=df.index)
        else:
            mask = pd.Series(False, index=df.index)

        return ~mask if negate else mask

    blocks: list[StubBlock | RowGroupBlock | RankingBlock] = []
    n = len(banner_cols)
    # Pre-slice once — reused for every question and every stat below.
    sub_dfs: list[pd.DataFrame] = [df[bc.mask] for bc in banner_cols]

    total = len(stub_configs)
    _pfx  = f"{tag} — " if tag else ""

    for q_idx, sc in enumerate(stub_configs, 1):

        # ── per-stub filter: restrict THIS entry's respondents ────────────────
        # Same filter syntax as the table-level "filter". Computed by re-running
        # this one entry on the filtered respondents (banner masks narrowed to
        # match), so base, %, stats and sig all use the filtered population.
        if sc.get("filter"):
            from dataclasses import replace as _dc_replace
            from surveyflow.steps.table.banner_builder import eval_filter
            fmask = eval_filter(df, sc["filter"], q_pos_to_meta, col_map).astype(bool)
            logger.info("%s[%d/%d] stub filter: %d/%d respondents",
                        _pfx, q_idx, total, int(fmask.sum()), len(df))
            f_cols = [_dc_replace(bc, mask=bc.mask[fmask]) for bc in banner_cols]
            sub_sc = {k: v for k, v in sc.items() if k not in ("filter", "filter_label")}
            f_blocks = compute_table(
                [sub_sc], f_cols, df[fmask], metadata, sig_config,
                col_map=col_map, q_pos_to_meta=q_pos_to_meta, tag=tag,
                custom_defs=custom_defs, lang=lang,
            )
            f_label = sc.get("filter_label")
            if f_label:
                for fb in f_blocks:
                    if hasattr(fb, "question_label"):
                        fb.question_label = f"{fb.question_label} (Base: {f_label})"
            blocks.extend(f_blocks)
            continue

        # ── row_group entry ───────────────────────────────────────────────────
        if sc.get("row_group"):
            grp_q = sc.get("items", [{}])[0].get("question", "row_group") if sc.get("items") else "row_group"
            logger.info("%s[%d/%d] %s (row_group)", _pfx, q_idx, total, grp_q)
            row_blocks = _compute_row_group(
                sc, banner_cols, df, sig_config, q_pos_to_meta or {}, lang=lang
            )
            blocks.extend(row_blocks)
            continue

        # ── custom_ref stub entry ─────────────────────────────────────────────
        if sc.get("type") == "custom_ref":
            ref_name  = sc.get("ref", "")
            choices   = (custom_defs or {}).get(ref_name, [])
            req_stats = sc.get("stats", ["base", "percent"])
            logger.info("%s[%d/%d] custom_ref:%s (%d choices)", _pfx, q_idx, total, ref_name, len(choices))
            if not choices:
                logger.warning("%s custom_ref '%s' not found in _custom_defs — skipping", _pfx, ref_name)
                continue
            # Base = all respondents per banner column
            cr_bases = _bases(lambda i: _wsum(df, banner_cols[i].mask),
                              range(len(banner_cols)), df)
            cr_rows: list[StubRow] = []
            for stat in DEFAULT_STATS_ORDER:
                if stat not in req_stats:
                    continue
                if stat == "base":
                    cr_rows.extend(_base_rows(cr_bases, df))
                elif stat == "percent":
                    for choice in choices:
                        flt    = choice.get("filter", {})
                        c_mask = _eval_filter_stub(flt) if flt else pd.Series(True, index=df.index)
                        cnts: dict[int, int]   = {}
                        pcts: dict[int, float] = {}
                        for i, bc in enumerate(banner_cols):
                            cnt     = _wsum(df, bc.mask & c_mask)
                            base    = cr_bases[i]
                            cnts[i] = cnt
                            pcts[i] = cnt / base if base else 0.0
                        cr_rows.append(StubRow(
                            label    = choice.get("label", str(choice.get("code", ""))),
                            row_type = "percent",
                            counts   = cnts,
                            values   = pcts,
                            code     = str(choice.get("code", "")),
                        ))
            if cr_rows:
                blocks.append(StubBlock(
                    question_code  = "_custom__",
                    question_label = ref_name,
                    answer_type    = "Custom",
                    rows           = cr_rows,
                ))
            continue

        q = sc.get("question")
        if not q:
            logger.warning("%s[%d/%d] skipping stub entry with no 'question' key: %s", _pfx, q_idx, total, sc)
            continue
        _log_meta  = _get_meta(q) or {}
        _log_label = (
            sc.get("title")
            or sc.get("label")
            or _i18n(_log_meta.get("question_i18n", {}), lang)
            or _log_meta.get("label")
            or q
        )
        logger.info("%s[%d/%d] %s — %s", _pfx, q_idx, total, q, _log_label)

        # ── sub-question reference: Q14_r10 syntax ────────────────────────────
        sub_ref = _parse_sub_q_ref(q, q_pos_to_meta or {})
        if sub_ref is not None:
            # Treat the sub-question as a flat SA/MA question
            sub_col      = _sub_q_col(sub_ref, q)
            sub_atype    = sub_ref.get("answer_type", "SA")
            sub_raw_cols = sub_ref.get("rawdata_columns", [])
            is_sub_ma    = sub_atype == "MA"
            col_choices  = sub_ref.get("choices_i18n", {})
            req_stats    = sc.get("stats", ["base", "percent"])

            # Label: datatable config > parent question_i18n + row_label
            parent_label_q = _SUB_Q_RE.match(q).group(1)  # type: ignore[union-attr]
            parent_meta    = (q_pos_to_meta or {}).get(parent_label_q, {})
            default_label  = (
                (_i18n(parent_meta.get("question_i18n", {}), lang) or parent_label_q)
                + f" — {sub_ref.get('row_label', q)}"
            )
            q_label = sc.get("label") or default_label

            if not is_sub_ma and sub_col not in df.columns:
                continue

            sub_bases = _bases(
                lambda i: (_base_count_ma(sub_dfs[i], sub_raw_cols) if is_sub_ma
                    else _base_count(sub_dfs[i], sub_col)),
                range(n), df,
            )
            _sub_ref_groups = [g for g in sc.get("groups", []) if not g.get("hidden", False)]
            sub_rows: list[StubRow] = []
            for stat in DEFAULT_STATS_ORDER:
                if stat not in req_stats:
                    continue
                if stat == "base":
                    sub_rows.extend(_base_rows(sub_bases, df))
                elif stat == "percent" and col_choices:
                    _choices_cfg_sr = sc.get("choices", [])
                    _scodes = sorted(col_choices.keys(), key=lambda x: int(x))
                    if is_sub_ma:
                        _batch = [_code_counts_ma_batch(sub_dfs[i], sub_raw_cols, _scodes) for i in range(n)]
                    else:
                        _batch = [_code_counts_sc_batch(sub_dfs[i], sub_col, _scodes) for i in range(n)]
                    _sa_sigs = (
                        {} if is_sub_ma
                        else _compute_sig_for_col(sub_col, _scodes, df, banner_cols, sig_config)
                    )

                    def _sr_pct_row(code: str) -> StubRow:
                        cnts_: dict[int, int]   = {i: _batch[i].get(code, 0) for i in range(n)}
                        pcts_: dict[int, float] = {i: cnts_[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(n)}
                        if is_sub_ma:
                            _bin = _ma_col_map(sub_raw_cols).get(code)
                            sig_ = _compute_sig_marks(_bin, "1", "SA", df, banner_cols, sig_config) if _bin else {}
                        else:
                            sig_ = _sa_sigs.get(code, {})
                        return StubRow(label=_clabel(col_choices, code), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                    def _sr_grp_row(grp_codes: list[str], label: str) -> StubRow:
                        if is_sub_ma:
                            g_cnts: dict[int, int] = {i: _code_count_ma_union(sub_dfs[i], sub_raw_cols, grp_codes) for i in range(n)}
                            g_sig = _compute_sig_ma_group(sub_raw_cols, grp_codes, df, banner_cols, sig_config)
                        else:
                            g_cnts = {i: sum(_batch[i].get(c, 0) for c in grp_codes) for i in range(n)}
                            g_sig = _compute_sig_group(sub_col, grp_codes, df, banner_cols, sig_config)
                        g_pcts: dict[int, float] = {i: g_cnts[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(n)}
                        return StubRow(label=label, row_type="group", counts=g_cnts, values=g_pcts, sig_marks=g_sig)

                    if _is_unified_choices(_choices_cfg_sr):
                        sub_rows.extend(_render_unified_choices_rows(
                            _choices_cfg_sr, _scodes, set(col_choices),
                            _sr_pct_row, _sr_grp_row,
                        ))
                    else:
                        # Legacy: groups first, then display_codes
                        for grp in _sub_ref_groups:
                            grp_codes = [str(c) for c in grp.get("codes", []) if str(c) in col_choices]
                            if not grp_codes: continue
                            sub_rows.append(_sr_grp_row(grp_codes, grp["label"]))
                            if grp.get("type", "combine") == "netted":
                                for code in grp_codes: sub_rows.append(_sr_pct_row(code))
                        _display_codes = _resolve_display_codes(_scodes, _choices_cfg_sr)
                        for code in _display_codes: sub_rows.append(_sr_pct_row(code))
            if sub_rows:
                blocks.append(StubBlock(
                    question_code=q.upper(),
                    question_label=q_label,
                    answer_type=sub_atype,
                    rows=sub_rows,
                ))
            continue

        # ── Regular question ──────────────────────────────────────────────────
        q_col  = _resolve(q)
        q_meta = _get_meta(q)

        if q_meta is None:
            continue

        atype        = q_meta["answer_type"]
        choices_i18n = q_meta.get("choices_i18n", {})
        req_stats    = sc.get("stats", ["base", "percent"])

        # Question label: datatable config > question_i18n["en"] > label > q
        q_label = (
            sc.get("label")
            or _i18n(q_meta.get("question_i18n", {}), lang)
            or q_meta.get("label")
            or q
        )

        # ── Matrix: paired mode (banner cols carry matrix_row_code or matrix_row_codes) ──
        # Activated when banner was built via nest_banner_with_matrix_rows (banner_matrix).
        # Instead of expanding the matrix into N sub-question blocks (one per brand),
        # produce a SINGLE block whose rows are the choice options.
        #
        # Two column variants:
        #   matrix_row_code  (str)        → single brand row: read {q_col}_r{code}
        #   matrix_row_codes (list[str])  → grouped brands:   stack/sum across all _r{rc} cols
        _is_paired = any(
            bc.matrix_row_code is not None or bc.matrix_row_codes is not None
            for bc in banner_cols
        )
        if atype in MATRIX_TYPES and _is_paired:
            sub_atype   = "MA" if atype == "Matrix_MA" else "SA"
            col_choices = choices_i18n.get("columns", {}) if isinstance(choices_i18n, dict) else {}

            # Build row_index → actual df column (supports new format rawdata_columns)
            row_col_map = _build_row_col_map(q_meta)

            def _paired_col(rc: str) -> str:
                """Resolve actual df column for a single matrix row code."""
                return row_col_map.get(rc) or f"{q_col}_r{rc}"

            def _paired_base(sub_df, rc: str) -> int:
                sm = next((s for s in q_meta.get("sub_questions", {}).values()
                           if str(s.get("row_index", "")) == rc), None)
                if sub_atype == "MA" and sm:
                    return _base_count_ma(sub_df, sm.get("rawdata_columns", []))
                col = _paired_col(rc)
                return _base_count(sub_df, col) if col in sub_df.columns else 0

            def _paired_cnt(sub_df, rc: str, code: str) -> int:
                sm = next((s for s in q_meta.get("sub_questions", {}).values()
                           if str(s.get("row_index", "")) == rc), None)
                if sub_atype == "MA" and sm:
                    return _code_count_ma(sub_df, sm.get("rawdata_columns", []), code)
                col = _paired_col(rc)
                return _code_count_sc(sub_df, col, code) if col in sub_df.columns else 0

            def _paired_grp_cnt(sub_df, rc: str, codes: list[str]) -> int:
                """Net/combine count for one matrix row: MA counts each
                respondent once (union); SA codes are mutually exclusive."""
                sm = next((s for s in q_meta.get("sub_questions", {}).values()
                           if str(s.get("row_index", "")) == rc), None)
                if sub_atype == "MA" and sm:
                    return _code_count_ma_union(sub_df, sm.get("rawdata_columns", []), codes)
                return sum(_paired_cnt(sub_df, rc, c) for c in codes)

            def _paired_base_at(i: int):
                bc = banner_cols[i]
                if bc.matrix_row_code is not None:
                    return _paired_base(sub_dfs[i], bc.matrix_row_code)
                if bc.matrix_row_codes is not None:
                    return sum(_paired_base(sub_dfs[i], rc) for rc in bc.matrix_row_codes)
                return 0

            paired_bases = _bases(_paired_base_at, range(len(banner_cols)), df)

            p_rows: list[StubRow] = []
            for stat in DEFAULT_STATS_ORDER:
                if stat not in req_stats:
                    continue
                if stat == "base":
                    p_rows.extend(_base_rows(paired_bases, df))
                elif stat == "percent" and col_choices:
                    _p_scodes = sorted(col_choices.keys(), key=lambda x: int(x))
                    _choices_cfg_p = sc.get("choices", [])

                    # Sig test for paired mode: each bc reads a different column.
                    def _p_col_fn(bc) -> str | None:
                        if bc.matrix_row_code is None:
                            return None
                        return row_col_map.get(bc.matrix_row_code) or f"{q_col}_r{bc.matrix_row_code}"
                    _p_sigs = _compute_sig_paired_mode(_p_scodes, banner_cols, df, _p_col_fn, sig_config)

                    def _p_cnt_for_code(code: str) -> dict[int, int]:
                        _cnts: dict[int, int] = {}
                        for _i, _bc in enumerate(banner_cols):
                            if _bc.matrix_row_code is not None:
                                _cnts[_i] = _paired_cnt(sub_dfs[_i], _bc.matrix_row_code, code)
                            elif _bc.matrix_row_codes is not None:
                                _cnts[_i] = sum(_paired_cnt(sub_dfs[_i], rc, code) for rc in _bc.matrix_row_codes)
                            else:
                                _cnts[_i] = 0
                        return _cnts

                    def _p_pct_row(code: str) -> StubRow:
                        cnts_ = _p_cnt_for_code(code)
                        pcts_ = {i: cnts_[i] / paired_bases[i] if paired_bases[i] else 0.0 for i in range(n)}
                        sig_  = _p_sigs.get(code, {})
                        return StubRow(label=_clabel(col_choices, code), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                    def _p_grp_row(grp_codes: list[str], label: str) -> StubRow:
                        g_cnts: dict[int, int] = {}
                        for _i, _bc in enumerate(banner_cols):
                            if _bc.matrix_row_code is not None:
                                g_cnts[_i] = _paired_grp_cnt(sub_dfs[_i], _bc.matrix_row_code, grp_codes)
                            elif _bc.matrix_row_codes is not None:
                                g_cnts[_i] = sum(_paired_grp_cnt(sub_dfs[_i], rc, grp_codes)
                                                 for rc in _bc.matrix_row_codes)
                            else:
                                g_cnts[_i] = 0
                        g_pcts: dict[int, float] = {i: g_cnts[i] / paired_bases[i] if paired_bases[i] else 0.0 for i in range(n)}
                        return StubRow(label=label, row_type="group", counts=g_cnts, values=g_pcts)

                    if _is_unified_choices(_choices_cfg_p):
                        p_rows.extend(_render_unified_choices_rows(
                            _choices_cfg_p, _p_scodes, set(col_choices),
                            _p_pct_row, _p_grp_row,
                        ))
                    else:
                        # Legacy: groups first, then display_codes
                        _p_groups = [g for g in sc.get("groups", []) if not g.get("hidden", False)]
                        _p_display_codes = _resolve_display_codes(_p_scodes, _choices_cfg_p)
                        for grp in _p_groups:
                            grp_codes = [str(c) for c in grp.get("codes", []) if str(c) in col_choices]
                            if not grp_codes: continue
                            p_rows.append(_p_grp_row(grp_codes, grp["label"]))
                            if grp.get("type", "combine") == "netted":
                                for code in grp_codes: p_rows.append(_p_pct_row(code))
                        for code in _p_display_codes: p_rows.append(_p_pct_row(code))
            if p_rows:
                blocks.append(StubBlock(
                    question_code  = q.upper(),
                    question_label = q_label,
                    answer_type    = atype,
                    rows           = p_rows,
                ))
            continue

        # ── Matrix: expand into one block per sub-question (row) ─────────────
        if atype in MATRIX_TYPES:
            sub_atype   = "MA" if atype == "Matrix_MA" else "SA"
            col_choices = choices_i18n.get("columns", {}) if isinstance(choices_i18n, dict) else {}
            mx_groups   = [g for g in sc.get("groups", []) if not g.get("hidden", False)]
            for sub_key, sub_meta in q_meta.get("sub_questions", {}).items():
                sub_col      = _sub_q_col(sub_meta, sub_key)
                sub_raw_cols = sub_meta.get("rawdata_columns", [])
                is_sub_ma    = sub_atype == "MA"
                row_label    = sub_meta.get("row_label", sub_col)
                if not is_sub_ma and sub_col not in df.columns:
                    continue
                sub_bases = _bases(
                    lambda i: (_base_count_ma(sub_dfs[i], sub_raw_cols) if is_sub_ma
                        else _base_count(sub_dfs[i], sub_col)),
                    range(n), df,
                )
                sub_rows: list[StubRow] = []
                for stat in DEFAULT_STATS_ORDER:
                    if stat not in req_stats:
                        continue
                    if stat == "base":
                        sub_rows.extend(_base_rows(sub_bases, df))
                    elif stat == "percent" and col_choices:
                        _choices_cfg_mx = sc.get("choices", [])
                        _scodes = sorted(col_choices.keys(), key=lambda x: int(x))
                        if is_sub_ma:
                            _batch = [_code_counts_ma_batch(sub_dfs[i], sub_raw_cols, _scodes) for i in range(n)]
                        else:
                            _batch = [_code_counts_sc_batch(sub_dfs[i], sub_col, _scodes) for i in range(n)]
                        _sa_sigs = (
                            {} if is_sub_ma
                            else _compute_sig_for_col(sub_col, _scodes, df, banner_cols, sig_config)
                        )

                        def _mx_pct_row(code: str) -> StubRow:
                            cnts_: dict[int, int]   = {i: _batch[i].get(code, 0) for i in range(n)}
                            pcts_: dict[int, float] = {i: cnts_[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(n)}
                            if is_sub_ma:
                                _bin = _ma_col_map(sub_raw_cols).get(code)
                                sig_ = _compute_sig_marks(_bin, "1", "SA", df, banner_cols, sig_config) if _bin else {}
                            else:
                                sig_ = _sa_sigs.get(code, {})
                            return StubRow(label=_clabel(col_choices, code), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                        def _mx_grp_row(grp_codes: list[str], label: str) -> StubRow:
                            if is_sub_ma:
                                g_cnts: dict[int, int] = {i: _code_count_ma_union(sub_dfs[i], sub_raw_cols, grp_codes) for i in range(n)}
                                g_sig = _compute_sig_ma_group(sub_raw_cols, grp_codes, df, banner_cols, sig_config)
                            else:
                                g_cnts = {i: sum(_batch[i].get(c, 0) for c in grp_codes) for i in range(n)}
                                g_sig = _compute_sig_group(sub_col, grp_codes, df, banner_cols, sig_config)
                            g_pcts: dict[int, float] = {i: g_cnts[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(n)}
                            return StubRow(label=label, row_type="group", counts=g_cnts, values=g_pcts, sig_marks=g_sig)

                        if _is_unified_choices(_choices_cfg_mx):
                            sub_rows.extend(_render_unified_choices_rows(
                                _choices_cfg_mx, _scodes, set(col_choices),
                                _mx_pct_row, _mx_grp_row,
                            ))
                        else:
                            # Legacy: mx_groups first, then display_codes
                            _display_codes = _resolve_display_codes(_scodes, _choices_cfg_mx)
                            for grp in mx_groups:
                                grp_codes = [str(c) for c in grp.get("codes", []) if str(c) in col_choices]
                                if not grp_codes: continue
                                sub_rows.append(_mx_grp_row(grp_codes, grp["label"]))
                                if grp.get("type", "combine") == "netted":
                                    for code in grp_codes: sub_rows.append(_mx_pct_row(code))
                            for code in _display_codes: sub_rows.append(_mx_pct_row(code))

                    elif stat == "nps":
                        # Matrix_SA sub-question NPS (e.g. per-brand 0-10/1-10
                        # recommend/liking scale) — mirrors the flat-SA "nps"
                        # branch above; was previously missing entirely for
                        # Matrix_SA, so "nps" in stats silently produced no
                        # row for any matrix question (see CLAUDE.md Step 3c).
                        if is_sub_ma or not col_choices:
                            continue
                        _choices_cfg_nps = sc.get("choices", [])
                        _nps_p_codes: list[str] = []
                        _nps_d_codes: list[str] = []
                        for _e in _choices_cfg_nps:
                            _etype = _e.get("type", "")
                            if _etype == "promoters":
                                _nps_p_codes.extend(str(c) for c in _e.get("codes", []))
                            elif _etype == "detractors":
                                _nps_d_codes.extend(str(c) for c in _e.get("codes", []))
                        if not _nps_p_codes and sc.get("nps_promoters"):
                            _nps_p_codes = [str(c) for c in sc["nps_promoters"]]
                        if not _nps_d_codes and sc.get("nps_detractors"):
                            _nps_d_codes = [str(c) for c in sc["nps_detractors"]]
                        if not _nps_p_codes and not _nps_d_codes:
                            continue
                        _nps_batch = [
                            _code_counts_sc_batch(sub_dfs[i], sub_col, _nps_p_codes + _nps_d_codes)
                            for i in range(n)
                        ]
                        nps_vals: dict[int, float] = {}
                        for i in range(n):
                            base = sub_bases[i]
                            if base == 0:
                                nps_vals[i] = 0.0
                                continue
                            p_cnt = sum(_nps_batch[i].get(c, 0) for c in _nps_p_codes)
                            d_cnt = sum(_nps_batch[i].get(c, 0) for c in _nps_d_codes)
                            nps_vals[i] = round((p_cnt / base - d_cnt / base) * 100, 2)
                        sub_rows.append(StubRow(
                            label=STAT_LABELS["nps"], row_type="nps",
                            counts={i: 0 for i in nps_vals}, values=nps_vals,
                        ))

                    elif stat in DESC_STATS:
                        if is_sub_ma:
                            # Matrix_MA: mean = avg number of columns selected per respondent
                            _mx_ma_cols = [c for c in sub_raw_cols if c in df.columns]
                            if not _mx_ma_cols:
                                continue
                            _mx_stat_vals: dict[int, float] = {}
                            for i in range(n):
                                _sub_ma = sub_dfs[i][[c for c in _mx_ma_cols if c in sub_dfs[i].columns]]
                                _base = sub_bases[i]
                                if _base == 0 or _sub_ma.empty:
                                    _mx_stat_vals[i] = 0.0
                                    continue
                                _num_ma = _sub_ma.apply(pd.to_numeric, errors="coerce")
                                _sels = _num_ma[_num_ma.notna().any(axis=1)].fillna(0).clip(0, 1).sum(axis=1)
                                if len(_sels) == 0:
                                    _mx_stat_vals[i] = 0.0
                                    continue
                                _mx_stat_vals[i] = _desc_stat(stat, _sels, sub_dfs[i])
                            sub_rows.append(StubRow(
                                label=STAT_LABELS[stat], row_type=stat,
                                counts={i: 0 for i in _mx_stat_vals}, values=_mx_stat_vals,
                            ))
                        else:
                            # Matrix_SA: mean of SA rating values per sub-question column
                            if not sub_col or sub_col not in df.columns:
                                continue
                            _mf = _extract_factors_from_choices(sc.get("choices", []))
                            if not _mf:
                                logger.warning(
                                    "%s%s_r%s: stat 'mean' requested but no factor could be "
                                    "resolved -- expected per-choice {\"code\":.., \"factor\":..} "
                                    "entries in \"choices\" (the only supported format). "
                                    "Mean will silently be 0.0 for this row.",
                                    _pfx, q.upper(), sub_meta.get("row_index", row_label),
                                )
                                sub_rows.append(StubRow(
                                    label=STAT_LABELS[stat], row_type=stat,
                                    counts={i: 0 for i in range(n)},
                                    values={i: 0.0 for i in range(n)},
                                ))
                                continue
                            _mx_stat_vals: dict[int, float] = {}
                            for i in range(n):
                                _raw = pd.to_numeric(sub_dfs[i][sub_col], errors="coerce").dropna()
                                if len(_raw) == 0:
                                    _mx_stat_vals[i] = 0.0
                                    continue
                                _num = _raw.map(lambda v: _mf.get(str(int(v)), _mf.get(int(v)))).dropna() if _mf else _raw
                                if len(_num) == 0:
                                    _mx_stat_vals[i] = 0.0
                                    continue
                                _mx_stat_vals[i] = _desc_stat(stat, _num, sub_dfs[i])
                            sub_rows.append(StubRow(
                                label=STAT_LABELS[stat], row_type=stat,
                                counts={i: 0 for i in _mx_stat_vals}, values=_mx_stat_vals,
                            ))
                if sub_rows:
                    blocks.append(StubBlock(
                        question_code=f"{q.upper()}_R{sub_meta.get('row_index','')}",
                        question_label=f"{q_label} — {row_label}",
                        answer_type=atype,
                        rows=sub_rows,
                    ))
            continue

        # ── Ranking question ──────────────────────────────────────────────────
        if atype == "ranking":
            # Each rank position is a separate column in rawdata_columns:
            #   rawdata_columns[0] = Rank 1 col, [1] = Rank 2 col, …
            rank_cols = q_meta.get("rawdata_columns", [])
            if not rank_cols or rank_cols[0] not in df.columns:
                continue

            mode     = sc.get("ranking_mode", "rank_dist")
            top_n    = sc.get("ranking_top_n", 0)
            sorted_codes = sorted(choices_i18n.keys(), key=lambda x: int(x))
            # max_pos capped at actual number of rank columns available
            max_pos = min(
                top_n if top_n > 0 else len(rank_cols),
                len(rank_cols),
            )

            if mode == "any_rank":
                # ── MA-style: each choice → % ranked at any position ──────
                any_bases = _bases(
                    lambda i: _base_count_rank_any(sub_dfs[i], rank_cols),
                    range(n), df,
                )
                any_rows: list[StubRow] = []
                for stat in DEFAULT_STATS_ORDER:
                    if stat not in req_stats:
                        continue
                    if stat == "base":
                        any_rows.extend(_base_rows(any_bases, df))
                    elif stat == "percent":
                        for code in sorted_codes:
                            cnts: dict[int, int]   = {}
                            pcts: dict[int, float] = {}
                            for i in range(n):
                                base = any_bases[i]
                                cnt  = _code_count_rank_any(sub_dfs[i], rank_cols, code)
                                cnts[i] = cnt
                                pcts[i] = cnt / base if base else 0.0
                            # sig: treat Rank_1 col as representative for the test
                            sig = _compute_sig_marks(
                                rank_cols[0], code, "SA", df, banner_cols, sig_config
                            )
                            any_rows.append(StubRow(
                                label=_clabel(choices_i18n, code), row_type="percent",
                                counts=cnts, values=pcts, sig_marks=sig, code=code,
                            ))
                flat_block = StubBlock(
                    question_code=q.upper(), question_label=q_label,
                    answer_type="ranking", rows=any_rows,
                )
                blocks.append(RankingBlock(
                    question_code=q.upper(), question_label=q_label,
                    answer_type="ranking", mode="any_rank",
                    sub_blocks=[flat_block],
                ))

            else:
                # ── rank_dist: one StubBlock per rank position ────────────
                rank_sub_blocks: list[StubBlock] = []
                for rank_pos in range(1, max_pos + 1):
                    rank_bases = _bases(
                        lambda i: _base_count_rank_at(sub_dfs[i], rank_cols, rank_pos),
                        range(n), df,
                    )
                    rank_rows: list[StubRow] = []
                    for stat in DEFAULT_STATS_ORDER:
                        if stat not in req_stats:
                            continue
                        if stat == "base":
                            rank_rows.extend(_base_rows(rank_bases, df))
                        elif stat == "percent":
                            for code in sorted_codes:
                                cnts = {}
                                pcts = {}
                                for i in range(n):
                                    base = rank_bases[i]
                                    cnt  = _code_count_rank_at(sub_dfs[i], rank_cols, code, rank_pos)
                                    cnts[i] = cnt
                                    pcts[i] = cnt / base if base else 0.0
                                sig = _compute_sig_marks(
                                    rank_cols[rank_pos - 1], code, "SA", df, banner_cols, sig_config
                                )
                                rank_rows.append(StubRow(
                                    label=_clabel(choices_i18n, code), row_type="percent",
                                    counts=cnts, values=pcts, sig_marks=sig, code=code,
                                ))
                    if rank_rows:
                        rank_sub_blocks.append(StubBlock(
                            question_code=f"RANK{rank_pos}",
                            question_label=f"Rank {rank_pos}",
                            answer_type="ranking",
                            rows=rank_rows,
                        ))
                if rank_sub_blocks:
                    blocks.append(RankingBlock(
                        question_code=q.upper(), question_label=q_label,
                        answer_type="ranking", mode="rank_dist",
                        sub_blocks=rank_sub_blocks,
                    ))
            continue

        # MA questions are always stored as binary columns (e.g. S12_1, S12_2 …).
        ma_raw_cols = q_meta.get("rawdata_columns", []) if atype == "MA" else []
        is_ma       = atype == "MA"

        # multiplenumber questions have NO bare q_col in rawdata — each choice
        # has its OWN numeric column instead (e.g. "D5_n2".."D5_n12"), matched
        # by trailing "_n{code}" suffix via _ma_col_map (same helper MA uses,
        # which also strips the "n" — see banner_builder.py for why).
        is_mn        = atype == "multiplenumber"
        mn_raw_cols  = q_meta.get("rawdata_columns", []) if is_mn else []

        if not is_ma and not is_mn and q_col not in df.columns:
            continue

        # base counts keyed by column index
        bases = _bases(
            lambda i: (_base_count_ma(sub_dfs[i], ma_raw_cols) if is_ma
                else _base_count_ma(sub_dfs[i], mn_raw_cols) if is_mn
                else _base_count(sub_dfs[i], q_col)),
            range(n), df,
        )

        # ── FT (freetext) question — dynamic choices auto-discovered from rawdata ──
        # Unique non-empty text values become percent rows (like SA with no predefined codes).
        # Sig test is not available for text values.
        if atype == "FT":
            ft_series = df[q_col].dropna().astype(str).str.strip()
            ft_unique  = sorted(ft_series[ft_series != ""].unique())
            ft_rows: list[StubRow] = []
            for stat in req_stats:
                if stat == "base":
                    ft_rows.extend(_base_rows(bases, df))
                elif stat == "percent":
                    for val in ft_unique:
                        cnts_ft: dict[int, int]   = {}
                        pcts_ft: dict[int, float] = {}
                        for i in range(n):
                            cnt     = _wsum(sub_dfs[i], sub_dfs[i][q_col].astype(str).str.strip().eq(val)
                                            & sub_dfs[i][q_col].notna())
                            cnts_ft[i] = cnt
                            pcts_ft[i] = cnt / bases[i] if bases[i] else 0.0
                        ft_rows.append(StubRow(
                            label=val, row_type="percent",
                            counts=cnts_ft, values=pcts_ft,
                        ))
            if ft_rows:
                blocks.append(StubBlock(
                    question_code=q.upper(),
                    question_label=q_label,
                    answer_type=atype,
                    rows=ft_rows,
                ))
            continue

        # ── multiplenumber question — one numeric column per choice/category ──
        # (e.g. budget-allocation questions: "how much did you spend on each
        # category"). No single q_col exists — each choice has its own raw
        # column, matched by trailing "_n{code}" suffix (mn_col_map). Produces
        # one row per category per requested stat: "percent" = % of
        # respondents who entered ANY value for that category; "mean" uses
        # the whole-question base as a COMMON denominator across every
        # category (missing category = 0), so if this is a constant-sum
        # allocation question (each respondent's row always adds up to the
        # same total — 10, 100, whatever the survey enforces), the category
        # means sum to that exact same total. "std"/"se"/"min"/"max" instead
        # describe the spread of values actually entered for that category,
        # so they keep the category's own non-null subset as before.
        if is_mn:
            mn_col_map    = _ma_col_map(mn_raw_cols)
            mn_codes      = sorted(choices_i18n.keys(), key=lambda x: int(x))
            mn_rows: list[StubRow] = []
            for stat in DEFAULT_STATS_ORDER:
                if stat not in req_stats:
                    continue
                if stat == "base":
                    mn_rows.extend(_base_rows(bases, df))
                elif stat == "percent":
                    for code in mn_codes:
                        col = mn_col_map.get(code)
                        cnts_mn: dict[int, int]   = {}
                        pcts_mn: dict[int, float] = {}
                        for i in range(n):
                            cnt = (_wsum(sub_dfs[i], sub_dfs[i][col].notna())
                                   if col and col in sub_dfs[i].columns else 0)
                            cnts_mn[i] = cnt
                            pcts_mn[i] = cnt / bases[i] if bases[i] else 0.0
                        mn_rows.append(StubRow(
                            label=_clabel(choices_i18n, code), row_type="percent",
                            counts=cnts_mn, values=pcts_mn, code=code,
                        ))
                elif stat == "mean":
                    # Common denominator (whole-question base) for every
                    # category, missing values treated as 0 — see note above
                    # on why this (not a per-category subset mean) is what
                    # makes category means sum to the respondent-level total.
                    for code in mn_codes:
                        col = mn_col_map.get(code)
                        mn_stat_vals: dict[int, float] = {}
                        for i in range(n):
                            base = bases[i]
                            if base == 0 or not col or col not in sub_dfs[i].columns:
                                mn_stat_vals[i] = 0.0
                                continue
                            _vals = pd.to_numeric(sub_dfs[i][col], errors="coerce").fillna(0)
                            _w = _weights(sub_dfs[i])
                            total = (_vals * _w).sum() if _w is not None else _vals.sum()
                            mn_stat_vals[i] = round(float(total) / base, 2)
                        mn_rows.append(StubRow(
                            label=f"{STAT_LABELS['mean']} — {_clabel(choices_i18n, code)}",
                            row_type="mean", counts={i: 0 for i in range(n)},
                            values=mn_stat_vals, code=code,
                        ))
                elif stat in DESC_STATS:
                    for code in mn_codes:
                        col = mn_col_map.get(code)
                        mn_stat_vals: dict[int, float] = {}
                        for i in range(n):
                            if not col or col not in sub_dfs[i].columns:
                                mn_stat_vals[i] = 0.0
                                continue
                            numeric = pd.to_numeric(sub_dfs[i][col], errors="coerce").dropna()
                            if len(numeric) == 0:
                                mn_stat_vals[i] = 0.0
                                continue
                            mn_stat_vals[i] = _desc_stat(stat, numeric, sub_dfs[i])
                        mn_rows.append(StubRow(
                            label=f"{STAT_LABELS[stat]} — {_clabel(choices_i18n, code)}",
                            row_type=stat, counts={i: 0 for i in range(n)},
                            values=mn_stat_vals, code=code,
                        ))
            if mn_rows:
                blocks.append(StubBlock(
                    question_code=q.upper(),
                    question_label=q_label,
                    answer_type=atype,
                    rows=mn_rows,
                ))
            continue

        def _sig_for_code(code: str) -> dict:
            """Sig marks for a code, routing to the correct column."""
            if is_ma:
                bin_col = _ma_col_map(ma_raw_cols).get(code)
                if bin_col:
                    return _compute_sig_marks(bin_col, "1", "SA", df, banner_cols, sig_config)
                return {}
            return _compute_sig_marks(q_col, code, atype, df, banner_cols, sig_config)

        rows: list[StubRow] = []

        for stat in DEFAULT_STATS_ORDER:
            if stat not in req_stats:
                continue

            if stat == "base":
                rows.extend(_base_rows(bases, df))

            elif stat == "percent" and atype == "NUM":
                # NUM has no predefined choices — each distinct numeric value
                # entered becomes its own category row, largest value first
                # (unlike FT's alphabetical-unique-text rows, sorted numerically).
                #
                # Optional grouping: a stub entry's "choices" array can define
                # ranges/buckets over these raw values using the SAME unified-
                # choices group mechanism as SA (e.g. Claude proposing age
                # bands "20-24", "25-30", … from the real value distribution)
                # — { "codes": ["20","21",...,"24"], "label": "20-24" }, plus
                # { "code": "20", "hidden": true } per raw value to hide the
                # individual rows once they're covered by a group. Without a
                # "choices" config (the non-AI / default path), every raw
                # value keeps showing as its own row, exactly as before.
                num_all = pd.to_numeric(df[q_col], errors="coerce").dropna()
                sorted_num_codes = [
                    str(int(v)) if float(v).is_integer() else str(v)
                    for v in sorted(num_all.unique(), reverse=True)
                ]
                avail_num_codes = set(sorted_num_codes)

                def _num_pct_row(val_str: str) -> StubRow:
                    val = float(val_str)
                    cnts_: dict[int, int]   = {}
                    pcts_: dict[int, float] = {}
                    for i in range(n):
                        cnt = _wsum(sub_dfs[i], pd.to_numeric(sub_dfs[i][q_col], errors="coerce") == val)
                        cnts_[i] = cnt
                        pcts_[i] = cnt / bases[i] if bases[i] else 0.0
                    return StubRow(label=val_str, row_type="percent",
                                   counts=cnts_, values=pcts_, code=val_str)

                def _num_grp_row(grp_vals: list[str], label: str) -> StubRow:
                    targets = [float(v) for v in grp_vals]
                    g_cnts: dict[int, int]   = {}
                    g_pcts: dict[int, float] = {}
                    for i in range(n):
                        col_numeric = pd.to_numeric(sub_dfs[i][q_col], errors="coerce")
                        cnt = _wsum(sub_dfs[i], col_numeric.isin(targets))
                        g_cnts[i] = cnt
                        g_pcts[i] = cnt / bases[i] if bases[i] else 0.0
                    return StubRow(label=label, row_type="group", counts=g_cnts, values=g_pcts)

                _choices_cfg_num = sc.get("choices", [])
                _num_quantile    = sc.get("num_quantile")
                if _is_unified_choices(_choices_cfg_num):
                    # Explicit manual "choices" groups always take priority
                    # over "num_quantile" — an explicit override wins.
                    rows.extend(_render_unified_choices_rows(
                        _choices_cfg_num, sorted_num_codes, avail_num_codes,
                        _num_pct_row, _num_grp_row,
                    ))
                elif _num_quantile:
                    # Auto quantile binning, computed fresh from the real
                    # data on every run (no manual pre-computed "choices"
                    # needed) — good default for skewed NUM data (income,
                    # spending) where equal-width bins leave most respondents
                    # crammed into 1-2 buckets. See _quantile_num_groups.
                    for grp_vals, label in _quantile_num_groups(num_all, int(_num_quantile)):
                        rows.append(_num_grp_row(grp_vals, label))
                else:
                    for code in sorted_num_codes:
                        rows.append(_num_pct_row(code))

            elif stat == "percent":
                if atype not in CODEABLE_TYPES or not choices_i18n:
                    continue

                _choices_cfg = sc.get("choices", [])
                sorted_codes  = sorted(choices_i18n.keys(), key=lambda x: int(x))

                # Batch: one value_counts (SA) or one .sum() (MA) per banner col.
                if is_ma:
                    _batch = [_code_counts_ma_batch(sub_dfs[i], ma_raw_cols, sorted_codes)
                              for i in range(n)]
                else:
                    _batch = [_code_counts_sc_batch(sub_dfs[i], q_col, sorted_codes)
                              for i in range(n)]

                # SA: pre-compute sig marks for all codes in one vectorized pass.
                # MA keeps per-code path (each code has its own binary column).
                _sa_sigs: dict[str, dict] = (
                    {} if is_ma
                    else _compute_sig_for_col(q_col, sorted_codes, df, banner_cols, sig_config)
                )

                def _cnt_pct_union(target: list[str]) -> tuple[dict, dict]:
                    """Count/pct for a union of codes (group summary rows)."""
                    _cnts: dict[int, int]   = {}
                    _pcts: dict[int, float] = {}
                    for _i in range(n):
                        _base = bases[_i]
                        _cnt  = (_code_count_ma_union(sub_dfs[_i], ma_raw_cols, target) if is_ma
                                 else sum(_batch[_i][c] for c in target))
                        _cnts[_i] = _cnt
                        _pcts[_i] = _cnt / _base if _base else 0.0
                    return _cnts, _pcts

                def _sa_pct_row(code: str) -> StubRow:
                    """Build a percent StubRow for a single code."""
                    cnts_: dict[int, int]   = {i: _batch[i][code] for i in range(n)}
                    pcts_: dict[int, float] = {i: cnts_[i] / bases[i] if bases[i] else 0.0
                                               for i in range(n)}
                    sig_ = _sa_sigs.get(code, {}) if not is_ma else _sig_for_code(code)
                    return StubRow(
                        label=_clabel(choices_i18n, code), row_type="percent",
                        counts=cnts_, values=pcts_, sig_marks=sig_, code=code,
                    )

                if _is_unified_choices(_choices_cfg):
                    def _sa_grp_row(grp_codes: list[str], label: str) -> StubRow:
                        g_cnts, g_pcts = _cnt_pct_union(grp_codes)
                        g_sig = (_compute_sig_ma_group(ma_raw_cols, grp_codes, df, banner_cols, sig_config)
                                 if is_ma else
                                 _compute_sig_group(q_col, grp_codes, df, banner_cols, sig_config))
                        return StubRow(label=label, row_type="group", counts=g_cnts,
                                       values=g_pcts, sig_marks=g_sig)
                    rows.extend(_render_unified_choices_rows(
                        _choices_cfg, sorted_codes, set(choices_i18n),
                        _sa_pct_row, _sa_grp_row,
                    ))
                else:
                    # ── Legacy mode: groups first, then display_codes ─────────────
                    # Default group type "combine": summary only; "netted": indented codes.
                    stub_groups   = [g for g in sc.get("groups", []) if not g.get("hidden", False)]
                    display_codes = _resolve_display_codes(sorted_codes, _choices_cfg)

                    for grp in stub_groups:
                        grp_codes = [str(c) for c in grp.get("codes", []) if str(c) in choices_i18n]
                        if not grp_codes:
                            continue
                        g_cnts, g_pcts = _cnt_pct_union(grp_codes)
                        rows.append(StubRow(
                            label=grp["label"], row_type="group",
                            counts=g_cnts, values=g_pcts,
                            sig_marks=(_compute_sig_ma_group(ma_raw_cols, grp_codes, df, banner_cols, sig_config)
                                       if is_ma else
                                       _compute_sig_group(q_col, grp_codes, df, banner_cols, sig_config)),
                        ))
                        if grp.get("type", "combine") == "netted":
                            for code in grp_codes:
                                rows.append(_sa_pct_row(code))

                    for code in display_codes:
                        rows.append(_sa_pct_row(code))

            elif stat == "nps":
                if atype not in CODEABLE_TYPES or not choices_i18n:
                    continue
                _choices_cfg_nps = sc.get("choices", [])
                _nps_p_codes: list[str] = []
                _nps_d_codes: list[str] = []
                for _e in _choices_cfg_nps:
                    _etype = _e.get("type", "")
                    if _etype == "promoters":
                        _nps_p_codes.extend(str(c) for c in _e.get("codes", []))
                    elif _etype == "detractors":
                        _nps_d_codes.extend(str(c) for c in _e.get("codes", []))
                # Fallback: explicit nps_promoters / nps_detractors keys on stub entry
                if not _nps_p_codes and sc.get("nps_promoters"):
                    _nps_p_codes = [str(c) for c in sc["nps_promoters"]]
                if not _nps_d_codes and sc.get("nps_detractors"):
                    _nps_d_codes = [str(c) for c in sc["nps_detractors"]]
                if not _nps_p_codes and not _nps_d_codes:
                    continue
                nps_vals: dict[int, float] = {}
                for i in range(n):
                    base = bases[i]
                    if base == 0:
                        nps_vals[i] = 0.0
                        continue
                    if is_ma:
                        p_cnt = _code_count_ma_union(sub_dfs[i], ma_raw_cols, _nps_p_codes)
                        d_cnt = _code_count_ma_union(sub_dfs[i], ma_raw_cols, _nps_d_codes)
                    else:
                        p_cnt = sum(_code_count_sc(sub_dfs[i], q_col, c) for c in _nps_p_codes)
                        d_cnt = sum(_code_count_sc(sub_dfs[i], q_col, c) for c in _nps_d_codes)
                    nps_vals[i] = round((p_cnt / base - d_cnt / base) * 100, 2)
                rows.append(StubRow(
                    label=STAT_LABELS["nps"], row_type="nps",
                    counts={i: 0 for i in nps_vals}, values=nps_vals,
                ))

            elif stat in DESC_STATS:
                if atype == "MA":
                    # MA mean = average number of codes selected per respondent.
                    # Base = respondents who saw the question (any binary col non-NaN).
                    _ma_bin = [c for c in ma_raw_cols if c in df.columns]
                    if not _ma_bin:
                        continue
                    stat_vals: dict[int, float] = {}
                    for i in range(n):
                        _sub_ma = sub_dfs[i][[c for c in _ma_bin if c in sub_dfs[i].columns]]
                        _base = bases[i]
                        if _base == 0 or _sub_ma.empty:
                            stat_vals[i] = 0.0
                            continue
                        _num_ma = _sub_ma.apply(pd.to_numeric, errors="coerce")
                        _sels = _num_ma[_num_ma.notna().any(axis=1)].fillna(0).clip(0, 1).sum(axis=1)
                        if len(_sels) == 0:
                            stat_vals[i] = 0.0
                            continue
                        stat_vals[i] = _desc_stat(stat, _sels, sub_dfs[i])
                    rows.append(StubRow(
                        label=STAT_LABELS[stat], row_type=stat,
                        counts={i: 0 for i in stat_vals}, values=stat_vals,
                    ))
                elif atype not in NUMERIC_TYPES:
                    continue
                else:
                    if atype == "SA" and not choices_i18n:
                        continue
                    # factor: maps code → numeric weight (SA only). Only supported
                    # format is per-choice {"code":.., "factor":..} entries inside
                    # "choices" -- no other key/shape is recognized (see
                    # _extract_factors_from_choices).
                    mean_factor: dict | None = None
                    if atype == "SA":
                        mean_factor = _extract_factors_from_choices(sc.get("choices", []))
                        if not mean_factor:
                            logger.warning(
                                "%s%s: stat '%s' requested but no factor could be resolved -- "
                                "expected per-choice {\"code\":.., \"factor\":..} entries in "
                                "\"choices\" (the only supported format). "
                                "%s will silently be 0.0 for this question.",
                                _pfx, q.upper(), stat, STAT_LABELS[stat],
                            )
                            rows.append(StubRow(
                                label=STAT_LABELS[stat], row_type=stat,
                                counts={i: 0 for i in range(n)},
                                values={i: 0.0 for i in range(n)},
                            ))
                            continue
                    stat_vals: dict[int, float] = {}
                    for i in range(n):
                        raw = pd.to_numeric(sub_dfs[i][q_col], errors="coerce").dropna()
                        if len(raw) == 0:
                            stat_vals[i] = 0.0
                            continue
                        if mean_factor:
                            numeric = raw.map(
                                lambda v: mean_factor.get(str(int(v)), mean_factor.get(int(v)))
                            ).dropna()
                        else:
                            numeric = raw
                        if len(numeric) == 0:
                            stat_vals[i] = 0.0
                            continue
                        stat_vals[i] = _desc_stat(stat, numeric, sub_dfs[i])
                    mean_sig: dict[int, str] = {}
                    if stat == "mean" and sig_config.get("enabled") and q_col in df.columns:
                        _all = pd.to_numeric(df[q_col], errors="coerce")
                        if mean_factor:
                            _all = _all.map(
                                lambda v: np.nan if pd.isna(v)
                                else mean_factor.get(str(int(v)), mean_factor.get(int(v)))
                            ).astype(float)
                        mean_sig = _compute_sig_mean(_all, banner_cols, sig_config, df)
                    rows.append(StubRow(
                        label=STAT_LABELS[stat], row_type=stat,
                        counts={i: 0 for i in stat_vals},
                        values=stat_vals,
                        sig_marks=mean_sig,
                    ))

        blocks.append(StubBlock(
            question_code=q.upper(),
            question_label=q_label,
            answer_type=atype,
            rows=rows,
        ))

    return blocks
