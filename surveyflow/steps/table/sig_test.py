"""Column significance testing for the data table.

One engine shared by every sig path in ``table_generator`` (SA vectorised,
MA / ranking per-code, matrix paired mode, group rows, mean rows).

Per-sheet options (``datatable.json`` → ``tables[]`` entry with ``show_sig``)
---------------------------------------------------------------------------
levels    : [90, 95]          uppercase letter = 95 %, lowercase = 90 %
method    : "independent"     Welch two-sample t-test (default)
            "related"         paired t-test — only valid for matrix brand
                              columns (``banner_matrix`` / horizontal matrix
                              paired mode); rejected elsewhere
min_base  : 30                skip a pair when either column has fewer
                              respondents answering the question
sig_pairs : [["A","B"], ...]  only test these letter pairs (default: all)
p_adjust  : null | "bonferroni" | "holm" | "fdr_bh"
            family = pairs actually tested on one row within one sig group
sig_total : "vs_rest"         Total vs X is tested as (Total minus X) vs X
                              (default)
            "overlap"         show_total "Total" sub-columns are tested as an
                              independent column (behaviour before 0.9; the
                              samples overlap, which understates differences)
            "none"            show_total columns get no test
The global Total column (``is_total``) is never tested — it has no letter.

n (and the 0/1 proportions) are computed on respondents who ANSWERED the
question inside the column, the same base the percentage uses.

Weighted tables (datatable.json ``"weight"``): means/proportions are weighted
(m = Σwy / Σw) and their variance uses Taylor linearization,
Var(m) = n/(n-1) · Σ w²(y - m)² / (Σw)², with n = real respondents; the t-test
is Welch's with Satterthwaite df on those variances. With all weights = 1 this
is exactly the unweighted Welch test. ``min_base`` always counts real
respondents (unweighted n).
"""
from __future__ import annotations

import warnings
from dataclasses import dataclass, field
from typing import Callable, Optional

import numpy as np
import pandas as pd
from scipy import stats as _scipy_stats

VALID_LEVELS    = {90, 95}
VALID_METHODS   = {"independent", "related"}
VALID_P_ADJUST  = {None, "bonferroni", "holm", "fdr_bh"}
VALID_SIG_TOTAL = {"overlap", "vs_rest", "none"}
DEFAULT_MIN_BASE = 30
DEFAULT_SIG_TOTAL = "vs_rest"

# sample_fn(col_index, mask) -> (row_index_labels, values[n, K], weights[n] | None)
# of the respondents inside *mask* who answered the question; values may be
# 0/1 or numeric (mean rows); weights is None for unweighted tables.
SampleFn = Callable[[int, pd.Series], "tuple[np.ndarray, np.ndarray]"]


class SigConfigError(ValueError):
    """Invalid sig-test configuration in datatable.json."""


@dataclass
class SigOptions:
    enabled:       bool = False
    levels:        tuple = (90, 95)
    method:        str = "independent"
    min_base:      int = DEFAULT_MIN_BASE
    p_adjust:      Optional[str] = None
    sig_pairs:     Optional[list] = None      # list of (letter, letter)
    sig_total:     str = DEFAULT_SIG_TOTAL
    sig_direction: str = "rows"
    col_letters:   Optional[dict] = None      # {banner_idx: letter} ("columns" mode)

    @classmethod
    def from_config(cls, cfg: Optional[dict]) -> "SigOptions":
        cfg = cfg or {}
        pairs = cfg.get("sig_pairs")
        return cls(
            enabled       = bool(cfg.get("enabled", False)),
            levels        = tuple(cfg.get("levels", [90, 95]) or ()),
            method        = cfg.get("method", "independent") or "independent",
            min_base      = int(cfg.get("min_base", DEFAULT_MIN_BASE)),
            p_adjust      = cfg.get("p_adjust"),
            sig_pairs     = [tuple(str(x).upper() for x in p) for p in pairs] if pairs else None,
            sig_total     = cfg.get("sig_total", DEFAULT_SIG_TOTAL) or DEFAULT_SIG_TOTAL,
            sig_direction = cfg.get("sig_direction", "rows"),
            col_letters   = cfg.get("col_letters"),
        )

    @property
    def alpha_high(self) -> Optional[float]:
        return 0.05 if 95 in self.levels else None

    @property
    def alpha_low(self) -> Optional[float]:
        return 0.10 if 90 in self.levels else None


def validate_sheet_sig(sheet: dict, *, paired_mode_available: bool, where: str = "") -> None:
    """Raise SigConfigError for an invalid sig sheet definition.

    *paired_mode_available* is True when the table uses ``banner_matrix`` or
    ``matrix_orientation: "horizontal"`` — the only layouts where the same
    respondents appear in two columns with different data (one per brand),
    which is what a paired test needs.
    """
    pfx = f"{where}: " if where else ""
    lv = sheet.get("levels", [90, 95])
    if not isinstance(lv, list) or not lv or not set(lv) <= VALID_LEVELS:
        raise SigConfigError(f"{pfx}'levels' must be a non-empty subset of [90, 95], got {lv!r}")
    method = sheet.get("method", "independent")
    if method not in VALID_METHODS:
        raise SigConfigError(f"{pfx}'method' must be 'independent' or 'related', got {method!r}")
    if method == "related" and not paired_mode_available:
        raise SigConfigError(
            f"{pfx}method 'related' (paired t-test) only applies to matrix brand columns "
            "(banner_matrix or matrix_orientation: 'horizontal'). Banner columns of an "
            "ordinary table hold different respondents of the same question, so there is "
            "nothing to pair — use 'independent'."
        )
    mb = sheet.get("min_base", DEFAULT_MIN_BASE)
    if isinstance(mb, bool) or not isinstance(mb, int) or mb < 2:
        raise SigConfigError(f"{pfx}'min_base' must be an integer >= 2, got {mb!r}")
    pa = sheet.get("p_adjust")
    if pa not in VALID_P_ADJUST:
        raise SigConfigError(f"{pfx}'p_adjust' must be null, 'bonferroni', 'holm' or 'fdr_bh', got {pa!r}")
    st = sheet.get("sig_total", DEFAULT_SIG_TOTAL)
    if st not in VALID_SIG_TOTAL:
        raise SigConfigError(f"{pfx}'sig_total' must be 'overlap', 'vs_rest' or 'none', got {st!r}")
    pairs = sheet.get("sig_pairs")
    if pairs is not None:
        ok = isinstance(pairs, list) and all(
            isinstance(p, list) and len(p) == 2
            and all(isinstance(x, str) and x.isalpha() and x.isupper() for x in p)
            and p[0] != p[1]
            for p in pairs
        )
        if not ok:
            raise SigConfigError(
                f"{pfx}'sig_pairs' must be a list of 2 different uppercase letters, "
                f'e.g. [["A","B"], ["B","C"]], got {pairs!r}'
            )


def describe(opts: SigOptions, *, paired_mode: bool = False, weight: Optional[str] = None) -> str:
    """One-line legend written under the sheet title."""
    parts = []
    if 95 in opts.levels:
        parts.append("Uppercase = 95%")
    if 90 in opts.levels:
        parts.append("lowercase = 90%")
    if opts.method == "related":
        method = "Paired t-test (matrix brand columns); Welch t-test elsewhere"
    else:
        method = "Welch t-test"
    if weight:
        method += f" (weighted by {weight}, Taylor linearization)"
    txt = f"Sig test: {', '.join(parts)}    |    Method: {method}    |    Min base: {opts.min_base}"
    if opts.p_adjust:
        txt += f"    |    p-values adjusted: {opts.p_adjust}"
    if opts.sig_pairs:
        txt += "    |    Pairs: " + ", ".join(f"{a}-{b}" for a, b in opts.sig_pairs)
    if opts.sig_total == "vs_rest":
        txt += "    |    Total tested vs the rest of Total"
    elif opts.sig_total == "overlap":
        txt += "    |    Total tested as an independent column"
    elif opts.sig_total == "none":
        txt += "    |    Total columns not tested"
    return txt


# ── statistics ────────────────────────────────────────────────────────────────

def welch(a1: np.ndarray, a2: np.ndarray) -> "tuple[np.ndarray, np.ndarray]":
    """Vectorised Welch t-test over K columns. a_j shape (n_j, K).
    Returns (t, p); p is NaN where the standard error is 0."""
    n1, n2 = a1.shape[0], a2.shape[0]
    m1, m2 = a1.mean(0), a2.mean(0)
    v1n = a1.var(0, ddof=1) / n1
    v2n = a2.var(0, ddof=1) / n2
    se = np.sqrt(v1n + v2n)
    valid = se > 0
    t = np.where(valid, (m1 - m2) / np.where(valid, se, 1.0), 0.0)
    denom = v1n ** 2 / (n1 - 1) + v2n ** 2 / (n2 - 1)
    dfw = np.where(denom > 0, (v1n + v2n) ** 2 / np.where(denom > 0, denom, 1.0), 1.0)
    p = np.where(valid, 2.0 * _scipy_stats.t.sf(np.abs(t), df=dfw), np.nan)
    return t, p


def _taylor_mean_var(a: np.ndarray, w: np.ndarray) -> "tuple[np.ndarray, np.ndarray]":
    """Weighted mean and Taylor-linearised variance of the mean, per column.
    a shape (n, K), w shape (n,)."""
    n = a.shape[0]
    sw = w.sum()
    m = (w[:, None] * a).sum(0) / sw
    v = n / (n - 1) * ((w[:, None] ** 2) * (a - m) ** 2).sum(0) / sw ** 2
    return m, v


def welch_weighted(a1: np.ndarray, w1: np.ndarray,
                   a2: np.ndarray, w2: np.ndarray) -> "tuple[np.ndarray, np.ndarray]":
    """Welch t-test on weighted means (Taylor variance, Satterthwaite df)."""
    n1, n2 = a1.shape[0], a2.shape[0]
    m1, v1 = _taylor_mean_var(a1, w1)
    m2, v2 = _taylor_mean_var(a2, w2)
    se = np.sqrt(v1 + v2)
    valid = se > 0
    t = np.where(valid, (m1 - m2) / np.where(valid, se, 1.0), 0.0)
    denom = v1 ** 2 / (n1 - 1) + v2 ** 2 / (n2 - 1)
    dfw = np.where(denom > 0, (v1 + v2) ** 2 / np.where(denom > 0, denom, 1.0), 1.0)
    p = np.where(valid, 2.0 * _scipy_stats.t.sf(np.abs(t), df=dfw), np.nan)
    return t, p


def paired_weighted(a1: np.ndarray, a2: np.ndarray, w: np.ndarray) -> "tuple[np.ndarray, np.ndarray]":
    """Paired t-test on the weighted mean difference (Taylor variance, df n-1)."""
    n = a1.shape[0]
    m, v = _taylor_mean_var(a1 - a2, w)
    se = np.sqrt(v)
    valid = se > 0
    t = np.where(valid, m / np.where(valid, se, 1.0), 0.0)
    p = np.where(valid, 2.0 * _scipy_stats.t.sf(np.abs(t), df=n - 1), np.nan)
    return t, p


def paired(a1: np.ndarray, a2: np.ndarray) -> "tuple[np.ndarray, np.ndarray]":
    """Vectorised paired t-test; rows of a1/a2 are the same respondents."""
    n = a1.shape[0]
    d = a1 - a2
    se = d.std(0, ddof=1) / np.sqrt(n)
    valid = se > 0
    t = np.where(valid, d.mean(0) / np.where(valid, se, 1.0), 0.0)
    p = np.where(valid, 2.0 * _scipy_stats.t.sf(np.abs(t), df=n - 1), np.nan)
    return t, p


def adjust_pvalues(p: np.ndarray, method: Optional[str]) -> np.ndarray:
    """Multiple-comparison adjustment (same results as statsmodels
    ``multipletests`` for bonferroni / holm / fdr_bh)."""
    p = np.asarray(p, dtype=float)
    m = p.size
    if method is None or m <= 1:
        return p.copy()
    if method == "bonferroni":
        return np.minimum(p * m, 1.0)
    order = np.argsort(p)
    ps = p[order]
    if method == "holm":
        adj = np.maximum.accumulate((m - np.arange(m)) * ps)
    elif method == "fdr_bh":
        adj = np.minimum.accumulate((ps * m / np.arange(1, m + 1))[::-1])[::-1]
    else:
        raise SigConfigError(f"unknown p_adjust method {method!r}")
    out = np.empty(m)
    out[order] = np.minimum(adj, 1.0)
    return out


# ── engine ────────────────────────────────────────────────────────────────────

def _group_key(bc, opts: SigOptions) -> Optional[str]:
    if opts.sig_direction == "columns":
        if getattr(bc, "from_total", False):
            return None
        return bc.matrix_row_code or (
            "|".join(bc.matrix_row_codes) if bc.matrix_row_codes else bc.subgroup_label
        )
    return bc.group_label + ("|" + "|".join(bc.level_labels) if bc.level_labels else "")


def run_sig(
    banner_cols: list,
    opts: SigOptions,
    sample_fn: SampleFn,
    n_rows: int,
    *,
    eligible: Optional[Callable[[int], bool]] = None,
    paired_test: bool = False,
) -> "list[dict[int, str]]":
    """Compare banner columns pairwise within each sig group.

    Returns one ``{banner_idx: marks}`` dict per row k (0..n_rows-1) of the
    sample arrays. The column with the higher value gets the other column's
    letter.
    """
    n_cols = len(banner_cols)
    out_marks: list[dict[int, list]] = [{i: [] for i in range(n_cols)} for _ in range(n_rows)]
    if not opts.enabled or n_rows == 0:
        return [{i: "" for i in range(n_cols)} for _ in range(n_rows)]

    letter_of = lambda i: (opts.col_letters or {}).get(i, banner_cols[i].letter)  # noqa: E731

    groups: dict[str, list[int]] = {}
    for i, bc in enumerate(banner_cols):
        if bc.is_total:
            continue
        if opts.sig_total == "none" and getattr(bc, "is_group_total", False):
            continue
        if eligible is not None and not eligible(i):
            continue
        key = _group_key(bc, opts)
        if key is None:
            continue
        groups.setdefault(key, []).append(i)

    allowed_pairs = (
        {frozenset(p) for p in opts.sig_pairs} if opts.sig_pairs else None
    )
    cache: dict[int, tuple] = {}

    def _sample(i: int, mask: pd.Series, cache_it: bool):
        if cache_it and i in cache:
            return cache[i]
        s = sample_fn(i, mask)
        if cache_it:
            cache[i] = s
        return s

    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", category=RuntimeWarning)
        for grp in groups.values():
            # results[k] = list of (p, winner, loser) for pairs tested on row k
            results: list[list] = [[] for _ in range(n_rows)]
            for a in range(len(grp)):
                for b in range(a + 1, len(grp)):
                    i1, i2 = grp[a], grp[b]
                    if allowed_pairs is not None and \
                            frozenset((letter_of(i1).upper(), letter_of(i2).upper())) not in allowed_pairs:
                        continue
                    bc1, bc2 = banner_cols[i1], banner_cols[i2]
                    m1, m2 = bc1.mask, bc2.mask
                    rest1 = rest2 = False
                    if opts.sig_total == "vs_rest" and not paired_test:
                        if getattr(bc1, "is_group_total", False) and not getattr(bc2, "is_group_total", False):
                            m1, rest1 = m1 & ~m2, True
                        elif getattr(bc2, "is_group_total", False) and not getattr(bc1, "is_group_total", False):
                            m2, rest2 = m2 & ~m1, True
                    idx1, a1, w1 = _sample(i1, m1, not rest1)
                    idx2, a2, w2 = _sample(i2, m2, not rest2)

                    if paired_test:
                        common = np.intersect1d(idx1, idx2)
                        if len(common) < opts.min_base:
                            continue
                        pos1 = pd.Index(idx1).get_indexer(common)
                        pos2 = pd.Index(idx2).get_indexer(common)
                        if w1 is None:
                            t, p = paired(a1[pos1], a2[pos2])
                        else:
                            t, p = paired_weighted(a1[pos1], a2[pos2], w1[pos1])
                    else:
                        if len(idx1) < opts.min_base or len(idx2) < opts.min_base:
                            continue
                        if w1 is None:
                            t, p = welch(a1, a2)
                        else:
                            t, p = welch_weighted(a1, w1, a2, w2)

                    for k in range(n_rows):
                        if np.isnan(p[k]):
                            continue
                        winner, loser = (i1, i2) if t[k] > 0 else (i2, i1)
                        results[k].append((p[k], winner, loser))

            for k in range(n_rows):
                if not results[k]:
                    continue
                padj = adjust_pvalues(np.array([r[0] for r in results[k]]), opts.p_adjust)
                for pv, (_, winner, loser) in zip(padj, results[k]):
                    letter = letter_of(loser)
                    if opts.alpha_high is not None and pv < opts.alpha_high:
                        out_marks[k][winner].append(letter.upper())
                    elif opts.alpha_low is not None and pv < opts.alpha_low:
                        out_marks[k][winner].append(letter.lower())

    return [{i: "".join(sorted(m[i], key=str.upper)) for i in range(n_cols)} for m in out_marks]


# ── sample builders ───────────────────────────────────────────────────────────

def answered(series: pd.Series) -> pd.Series:
    """True where the respondent has a value for the question column."""
    return series.notna() & (series.astype(str).str.strip() != "")


def _w_of(weights: Optional[pd.Series], sel: pd.Series) -> Optional[np.ndarray]:
    return None if weights is None else weights[sel].to_numpy(dtype=float)


def indicator_sampler(col: pd.Series, code_sets: "list[set[float]]",
                      weights: Optional[pd.Series] = None) -> SampleFn:
    """0/1 samples: row k = 1 when the answer is in code_sets[k].
    Respondents without an answer are excluded (base = answerers)."""
    num = pd.to_numeric(col, errors="coerce")
    ok = answered(col)
    targets = [np.array(sorted(s), dtype=float) for s in code_sets]

    def fn(_i: int, mask: pd.Series):
        sel = mask & ok
        vals = num[sel].to_numpy(dtype=float)
        arr = np.column_stack([np.isin(vals, t) for t in targets]).astype(float) \
            if targets else np.empty((len(vals), 0))
        return sel[sel].index.to_numpy(), arr, _w_of(weights, sel)
    return fn


def ma_union_sampler(frame: pd.DataFrame, sel_cols: list,
                     weights: Optional[pd.Series] = None) -> SampleFn:
    """0/1 samples for an MA net row: 1 = any of *sel_cols* == 1.
    Answered = any column of the question (all of *frame*) is non-NaN."""
    num = frame.apply(pd.to_numeric, errors="coerce")
    ok = num.notna().any(axis=1)
    hit = (num[sel_cols] == 1).any(axis=1).astype(float)

    def fn(_i: int, mask: pd.Series):
        sel = mask & ok
        return sel[sel].index.to_numpy(), hit[sel].to_numpy()[:, None], _w_of(weights, sel)
    return fn


def value_sampler(values: pd.Series, weights: Optional[pd.Series] = None) -> SampleFn:
    """Numeric samples (one row) for mean sig; NaN values are excluded."""
    ok = values.notna()

    def fn(_i: int, mask: pd.Series):
        sel = mask & ok
        return (sel[sel].index.to_numpy(), values[sel].to_numpy(dtype=float)[:, None],
                _w_of(weights, sel))
    return fn
