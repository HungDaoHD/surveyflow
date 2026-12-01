"""Derived variables — ``data/derived.json``.

New variables are built from rawdata at run time, every time the pipeline
runs the table step: rawdata.csv / metadata.json on disk are never modified,
so re-ingesting data from QMe never loses or desynchronises them. The result
is an in-memory DataFrame + metadata where each derived variable looks like a
real question (label, answer_type, choices_i18n, rawdata_columns, position),
so every table feature (banner, stub, filter, weight, sig) works on it.

``derived.json`` is a list of definitions applied in order — a later one may
use an earlier one. Operations (``"op"``):

recode        SA or MA from conditions (filter syntax of datatable.json, plus
              ``"range"`` / ``"not"``)
compute       NUM from an arithmetic expression over columns/questions
count_ma      NUM = number of codes chosen in an MA question
combine       MA = union of several SA/MA questions
ranking_score multiplenumber = score per item of a ranking question

See CLAUDE.md ("Biến phái sinh — derived.json") for the full schema.
"""
from __future__ import annotations

import ast
import json
import logging
import re
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from surveyflow.steps.table.banner_builder import _ma_col_map, eval_filter

logger = logging.getLogger(__name__)

DERIVED_FILE = "derived.json"
OPS = ("recode", "compute", "count_ma", "combine", "ranking_score", "rim_weight", "stack",
       "kmeans")
_NAME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*$")
_REF_RE = re.compile(r"\[([^\[\]]+)\]")


class DerivedConfigError(ValueError):
    """Invalid derived.json definition."""


# ── loading ───────────────────────────────────────────────────────────────────

def load_derived_config(source: "str | Path | list | None") -> list[dict]:
    if source is None:
        return []
    if isinstance(source, list):
        return source
    path = Path(source)
    with path.open(encoding="utf-8") as f:
        cfg = json.load(f)
    if isinstance(cfg, dict):
        cfg = cfg.get("variables", [])
    if not isinstance(cfg, list):
        raise DerivedConfigError(f"{path}: expected a list of variable definitions")
    return cfg


# ── helpers ───────────────────────────────────────────────────────────────────

def _i18n(v: Any) -> dict:
    if v is None:
        return {}
    if isinstance(v, dict):
        return {k: str(x) for k, x in v.items()}
    return {"vi": str(v), "en": str(v)}


def _lookup(metadata: dict) -> "tuple[dict, dict]":
    from surveyflow.steps.table.table_step import _build_lookup_maps
    return _build_lookup_maps(metadata)


class _Ctx:
    """df + metadata being built, with label lookups kept up to date."""

    def __init__(self, df: pd.DataFrame, metadata: dict):
        self.df = df
        self.metadata = metadata
        self.refresh()

    def refresh(self) -> None:
        self.col_map, self.q_meta = _lookup(self.metadata)

    def meta(self, q: str, where: str) -> dict:
        m = self.q_meta.get(q)
        if not m:
            raise DerivedConfigError(f"{where}: question '{q}' not found in metadata")
        return m

    def mask(self, flt: "dict | None") -> pd.Series:
        return eval_filter(self.df, flt, self.q_meta, self.col_map).fillna(False).astype(bool)

    def numeric(self, ref: str, where: str) -> pd.Series:
        """A numeric column by df column name or single-column question label."""
        if ref in self.df.columns:
            return pd.to_numeric(self.df[ref], errors="coerce")
        m = self.q_meta.get(ref)
        if m:
            cols = m.get("rawdata_columns") or []
            if m.get("answer_type") in ("MA", "Matrix_SA", "Matrix_MA", "multiplenumber", "ranking") \
                    or len(cols) != 1:
                raise DerivedConfigError(
                    f"{where}: '{ref}' is {m.get('answer_type')} with {len(cols)} columns — "
                    f"refer to one column (e.g. '{cols[0] if cols else ref}') or use count_ma")
            if cols[0] in self.df.columns:
                return pd.to_numeric(self.df[cols[0]], errors="coerce")
        raise DerivedConfigError(f"{where}: no column or question named '{ref}'")

    def answered_codes(self, q: str, where: str) -> "tuple[pd.Series, dict[str, pd.Series]]":
        """(answered mask, {code: chosen mask}) for an SA or MA question."""
        m = self.meta(q, where)
        atype = m.get("answer_type")
        codes = sorted((m.get("choices_i18n") or {}).keys(), key=lambda c: float(c))
        if atype == "MA":
            cmap = {c: col for c, col in _ma_col_map(m.get("rawdata_columns", [])).items()
                    if col in self.df.columns}
            if not cmap:
                raise DerivedConfigError(f"{where}: MA '{q}' has no binary columns in rawdata")
            frame = self.df[list(cmap.values())].apply(pd.to_numeric, errors="coerce")
            answered = frame.notna().any(axis=1)
            chosen = {c: pd.to_numeric(self.df[col], errors="coerce").fillna(0) == 1
                      for c, col in cmap.items()}
            return answered, chosen
        if atype == "SA":
            x = self.numeric(q, where)
            return x.notna(), {c: x == float(c) for c in codes}
        raise DerivedConfigError(f"{where}: '{q}' is {atype}; only SA or MA can be used here")


# ── vectorised safe expression (compute) ──────────────────────────────────────

_FUNCS = {"sum", "mean", "min", "max"}


def _eval_expr(expr: str, ctx: _Ctx, where: str, fillna: "float | None") -> pd.Series:
    refs: dict[str, pd.Series] = {}

    def _sub(m: re.Match) -> str:
        name = f"__r{len(refs)}"
        s = ctx.numeric(m.group(1).strip(), where)
        refs[name] = s.fillna(fillna) if fillna is not None else s
        return name

    src = _REF_RE.sub(_sub, expr)
    try:
        tree = ast.parse(src, mode="eval")
    except SyntaxError as e:
        raise DerivedConfigError(f"{where}: invalid expression '{expr}': {e.msg}") from None
    idx = ctx.df.index

    def ev(node):
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) \
                and not isinstance(node.value, bool):
            return pd.Series(float(node.value), index=idx)
        if isinstance(node, ast.Name) and node.id in refs:
            return refs[node.id].astype(float)
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.USub, ast.UAdd)):
            v = ev(node.operand)
            return -v if isinstance(node.op, ast.USub) else v
        if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            a, b = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Add):
                return a + b
            if isinstance(node.op, ast.Sub):
                return a - b
            if isinstance(node.op, ast.Mult):
                return a * b
            return a / b.where(b != 0)              # x / 0 → NaN
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) \
                and node.func.id in _FUNCS and node.args and not node.keywords:
            frame = pd.concat([ev(a) for a in node.args], axis=1)
            f = node.func.id
            if f == "sum":
                return frame.sum(axis=1, min_count=1)
            return getattr(frame, f)(axis=1)
        raise DerivedConfigError(
            f"{where}: '{expr}' — only numbers, [refs], + - * /, parentheses and "
            f"sum/mean/min/max(...) are allowed")

    return ev(tree)


# ── operations: each returns (columns: {col: Series}, meta: dict) ─────────────

def _choices_list(d: dict, where: str) -> list[dict]:
    ch = d.get("choices")
    if not isinstance(ch, list) or not ch:
        raise DerivedConfigError(f"{where}: 'choices' must be a non-empty list")
    for c in ch:
        if "code" not in c:
            raise DerivedConfigError(f"{where}: every choice needs a 'code'")
    return ch


def _op_recode(d: dict, ctx: _Ctx, where: str):
    name = d["name"]
    atype = d.get("answer_type", "SA")
    if atype not in ("SA", "MA"):
        raise DerivedConfigError(f"{where}: recode answer_type must be 'SA' or 'MA'")
    choices = _choices_list(d, where)
    base = ctx.mask(d.get("base"))
    choice_meta = {str(c["code"]): _i18n(c.get("label", c["code"])) for c in choices}

    if atype == "SA":
        out = pd.Series(np.nan, index=ctx.df.index)
        for c in choices:                                   # first match wins
            hit = base & out.isna() & ctx.mask(c.get("filter"))
            out[hit] = float(c["code"])
        if d.get("else") is not None:
            e = d["else"]
            out[base & out.isna()] = float(e["code"])
            choice_meta[str(e["code"])] = _i18n(e.get("label", e["code"]))
        return {name: out}, {"answer_type": "SA", "choices_i18n": choice_meta,
                             "rawdata_columns": [name]}

    cols = {}
    for c in choices:
        col = f"{name}_{c['code']}"
        cols[col] = ctx.mask(c.get("filter")).astype(float).where(base)
    return cols, {"answer_type": "MA", "choices_i18n": choice_meta,
                  "rawdata_columns": list(cols)}


def _op_compute(d: dict, ctx: _Ctx, where: str):
    if "expr" not in d:
        raise DerivedConfigError(f"{where}: compute needs 'expr'")
    out = _eval_expr(str(d["expr"]), ctx, where, d.get("fillna"))
    out = out.replace([np.inf, -np.inf], np.nan)
    if d.get("round") is not None:
        out = out.round(int(d["round"]))
    out = out.where(ctx.mask(d.get("base")))
    return {d["name"]: out}, {"answer_type": "NUM", "choices_i18n": {},
                              "rawdata_columns": [d["name"]]}


def _op_count_ma(d: dict, ctx: _Ctx, where: str):
    q = d.get("question") or ""
    answered, chosen = ctx.answered_codes(q, where)
    if ctx.meta(q, where).get("answer_type") != "MA":
        raise DerivedConfigError(f"{where}: count_ma needs an MA question, '{q}' is not")
    codes = [str(c) for c in d["codes"]] if d.get("codes") else list(chosen)
    missing = [c for c in codes if c not in chosen]
    if missing:
        raise DerivedConfigError(f"{where}: codes {missing} not in '{q}'")
    cnt = sum((chosen[c].astype(float) for c in codes), pd.Series(0.0, index=ctx.df.index))
    out = cnt.where(answered & ctx.mask(d.get("base")))
    return {d["name"]: out}, {"answer_type": "NUM", "choices_i18n": {},
                              "rawdata_columns": [d["name"]]}


def _op_combine(d: dict, ctx: _Ctx, where: str):
    sources = d.get("sources") or []
    if len(sources) < 1:
        raise DerivedConfigError(f"{where}: combine needs 'sources' (list of SA/MA questions)")
    answered = pd.Series(False, index=ctx.df.index)
    chosen_by_code: dict[str, pd.Series] = {}
    labels: dict[str, dict] = {}
    for q in sources:
        ans, chosen = ctx.answered_codes(q, where)
        answered |= ans
        ci = ctx.meta(q, where).get("choices_i18n") or {}
        for c, m in chosen.items():
            chosen_by_code[c] = chosen_by_code.get(c, pd.Series(False, index=ctx.df.index)) | m
            labels.setdefault(c, ci.get(c) or {"vi": c, "en": c})
    if d.get("choices"):
        sel = {str(c["code"]): c for c in d["choices"]}
        missing = [c for c in sel if c not in chosen_by_code]
        if missing:
            raise DerivedConfigError(f"{where}: codes {missing} not found in {sources}")
        codes = list(sel)
        for c, e in sel.items():
            if e.get("label") is not None:
                labels[c] = _i18n(e["label"])
    else:
        codes = sorted(chosen_by_code, key=float)
    base = answered & ctx.mask(d.get("base"))
    name = d["name"]
    cols = {f"{name}_{c}": chosen_by_code[c].astype(float).where(base) for c in codes}
    return cols, {"answer_type": "MA", "choices_i18n": {c: labels[c] for c in codes},
                  "rawdata_columns": list(cols)}


def _op_ranking_score(d: dict, ctx: _Ctx, where: str):
    q = d.get("question") or ""
    m = ctx.meta(q, where)
    if m.get("answer_type") != "ranking":
        raise DerivedConfigError(f"{where}: ranking_score needs a ranking question, '{q}' is not")
    rank_cols = [c for c in m.get("rawdata_columns", []) if c in ctx.df.columns]
    if not rank_cols:
        raise DerivedConfigError(f"{where}: ranking '{q}' has no columns in rawdata")
    n = len(rank_cols)
    scores = d.get("scores") or {str(p): n - p + 1 for p in range(1, n + 1)}
    scores = {int(k): float(v) for k, v in scores.items()}
    if any(p < 1 or p > n for p in scores):
        raise DerivedConfigError(f"{where}: scores positions must be 1..{n}")
    ranks = [pd.to_numeric(ctx.df[c], errors="coerce") for c in rank_cols]
    base = pd.concat(ranks, axis=1).notna().any(axis=1) & ctx.mask(d.get("base"))
    name = d["name"]
    ci = m.get("choices_i18n") or {}
    cols = {}
    for code in sorted(ci, key=float):
        s = pd.Series(np.nan, index=ctx.df.index)
        for pos, r in enumerate(ranks, 1):
            if pos in scores:
                s[(r == float(code)) & s.isna()] = scores[pos]
        cols[f"{name}_n{code}"] = s.where(base)
    # respondents in base who did not rank an item stay NaN for it: the table's
    # multiplenumber "percent" = % who ranked it in a scored position, and
    # "mean" (common base, missing = 0) = average score over the base
    return cols, {"answer_type": "multiplenumber", "choices_i18n": dict(ci),
                  "rawdata_columns": list(cols)}


def _op_rim_weight(d: dict, ctx: _Ctx, where: str):
    """Rim weighting (raking / iterative proportional fitting).

    ``targets``: [{"question": Q, "targets": {code: share}}] — shares in % or
    proportions (each dimension is normalised to sum 1). Respondents inside
    ``base`` get a weight (mean 1 over the base); a respondent with no answer
    on a dimension is simply not adjusted on it. ``cap: [lo, hi]`` trims the
    weights (relative to mean 1) after every iteration."""
    dims = d.get("targets") or []
    if not dims:
        raise DerivedConfigError(f"{where}: rim_weight needs 'targets'")
    base = ctx.mask(d.get("base"))
    if not base.any():
        raise DerivedConfigError(f"{where}: base is empty")
    max_iter = int(d.get("max_iter", 100))
    tol = float(d.get("tolerance", 1e-4))
    cap = d.get("cap")
    lo_cap, hi_cap = (float(cap[0]), float(cap[1])) if cap else (None, None)
    if cap and not (0 <= lo_cap <= 1 <= hi_cap):
        raise DerivedConfigError(f"{where}: cap must be [lo, hi] with lo ≤ 1 ≤ hi")

    prepared = []
    for k, dim in enumerate(dims, 1):
        q = dim.get("question") or ""
        tg = dim.get("targets") or {}
        x = ctx.numeric(q, f"{where} targets #{k}")[base]
        shares = {float(c): float(v) for c, v in tg.items()}
        tot = sum(shares.values())
        if tot <= 0 or any(v < 0 for v in shares.values()):
            raise DerivedConfigError(f"{where}: targets of '{q}' must be ≥ 0 and not all 0")
        shares = {c: v / tot for c, v in shares.items()}
        present = set(x.dropna().unique())
        extra = sorted(present - set(shares))
        if extra:
            raise DerivedConfigError(
                f"{where}: '{q}' has code(s) {[int(c) if c.is_integer() else c for c in extra]} "
                f"in the data but no target — add them (target 0 is not allowed for "
                f"existing respondents) or exclude them with 'base'")
        empty = [c for c, v in shares.items() if v > 0 and c not in present]
        if empty:
            raise DerivedConfigError(
                f"{where}: '{q}' target code(s) {empty} have no respondent in the base")
        zero = [c for c, v in shares.items() if v == 0 and c in present]
        if zero:
            raise DerivedConfigError(f"{where}: '{q}' code(s) {zero} have respondents but target 0")
        prepared.append((q, x, shares))

    w = pd.Series(1.0, index=base[base].index)
    n = len(w)
    converged = False
    for it in range(1, max_iter + 1):
        for q, x, shares in prepared:
            ok = x.notna()
            tot = w[ok].sum()
            sums = w[ok].groupby(x[ok]).sum()
            factor = pd.Series({c: shares[c] * tot / sums[c] for c in sums.index})
            w[ok] = w[ok] * x[ok].map(factor)
        if lo_cap is not None:
            w = w * (n / w.sum())
            w = w.clip(lo_cap, hi_cap)
        gap = 0.0
        for q, x, shares in prepared:
            ok = x.notna()
            got = w[ok].groupby(x[ok]).sum() / w[ok].sum()
            gap = max(gap, max(abs(got.get(c, 0.0) - s) for c, s in shares.items()))
        if gap < tol:
            converged = True
            break
    w = w * (n / w.sum())
    if lo_cap is not None:                     # keep the cap AND mean 1
        for _ in range(100):
            w = w.clip(lo_cap, hi_cap)
            w = w * (n / w.sum())
            if w.max() <= hi_cap + 1e-9 and w.min() >= lo_cap - 1e-9:
                break
    if not converged:
        logger.warning("%s: rim weighting did not converge in %d iterations (max gap %.4f)%s",
                       where, max_iter, gap, " — cap may be too tight" if cap else "")
    eff = float(w.sum() ** 2 / (n * (w ** 2).sum()))
    logger.info("%s: rim weights n=%d, %d iteration(s), min %.3f / max %.3f, "
                "efficiency %.1f%%", where, n, it, w.min(), w.max(), eff * 100)
    out = pd.Series(np.nan, index=ctx.df.index)
    out[w.index] = w
    return {d["name"]: out}, {"answer_type": "NUM", "choices_i18n": {},
                              "rawdata_columns": [d["name"]],
                              "weight_info": {"iterations": it, "converged": converged,
                                              "efficiency": round(eff, 4),
                                              "min": round(float(w.min()), 4),
                                              "max": round(float(w.max()), 4)}}


def _op_kmeans(d: dict, ctx: _Ctx, where: str):
    """Segmentation variable (SA "Cluster 1..k") from k-means on numeric
    columns/questions — same algorithm as the "kmeans" analysis, so the
    analysis sheet profiles exactly these segments when given the same x/k/seed."""
    from surveyflow.steps.analysis import methods as M
    refs = d.get("x") or []
    if not refs:
        raise DerivedConfigError(f"{where}: kmeans needs 'x'")
    cols: dict = {}
    for r in refs:
        if r in ctx.df.columns:
            cols[r] = pd.to_numeric(ctx.df[r], errors="coerce")
            continue
        m = ctx.meta(r, where)
        rc = m.get("rawdata_columns") or []
        if m.get("answer_type") in ("MA", "multiplenumber"):
            rc = list(_ma_col_map(rc).values())
        for c in rc:
            if c in ctx.df.columns:
                cols[c] = pd.to_numeric(ctx.df[c], errors="coerce")
    X = pd.DataFrame(cols)
    if d.get("fillna") is not None:
        X = X.fillna(float(d["fillna"]))
    X = X[ctx.mask(d.get("base"))].dropna()
    if len(X) < 10:
        raise DerivedConfigError(f"{where}: kmeans needs at least 10 complete cases, got {len(X)}")
    Z = M.prepare_cluster_matrix(X, d.get("scale", "zscore"))
    seed = int(d.get("seed", 42))
    k = d.get("k", "auto")
    if k == "auto":
        ks = list(range(2, max(3, int(d.get("max_k", 8))) + 1))
        k = M.knee(ks, [M.kmeans(Z, kk, seed=seed)[2] for kk in ks])
    k = int(k)
    lab, _, _ = M.kmeans(Z, k, seed=seed)
    out = pd.Series(np.nan, index=ctx.df.index)
    out[X.index] = lab + 1
    logger.info("%s: k-means k=%d on %d respondent(s)", where, k, len(X))
    return {d["name"]: out}, {"answer_type": "SA",
                              "choices_i18n": {str(i): {"vi": f"Nhóm {i}", "en": f"Cluster {i}"}
                                               for i in range(1, k + 1)},
                              "rawdata_columns": [d["name"]]}


_OP_FN = {"recode": _op_recode, "compute": _op_compute, "count_ma": _op_count_ma,
          "combine": _op_combine, "ranking_score": _op_ranking_score,
          "rim_weight": _op_rim_weight, "kmeans": _op_kmeans}


# ── stack: one row per respondent × item (product test, multi-brand) ──────────

def _rename_prefix(obj, old: str, new: str):
    """Replace a leading ``old`` by ``new`` in column names / labels / keys
    (recursively in lists and dicts), e.g. Q5_A_1 → LIKING_1."""
    if isinstance(obj, str):
        return new + obj[len(old):] if obj == old or obj.startswith(old + "_") else obj
    if isinstance(obj, list):
        return [_rename_prefix(v, old, new) for v in obj]
    if isinstance(obj, dict):
        return {_rename_prefix(k, old, new): _rename_prefix(v, old, new) for k, v in obj.items()}
    return obj


def _question_cols(m: dict) -> list[str]:
    cols = list(m.get("rawdata_columns") or [])
    cols += [c for c in (m.get("rawdata_other_columns") or []) if c not in cols]
    return cols


def _build_stack(d: dict, ctx: _Ctx, where: str) -> "tuple[pd.DataFrame, dict]":
    id_cfg = d.get("id") or {}
    id_name = str(id_cfg.get("name") or "STACK_ID")
    items = d.get("items") or []
    variables = d.get("variables") or []
    if len(items) < 1 or not variables:
        raise DerivedConfigError(f"{where}: stack needs 'items' and 'variables'")
    for v in variables:
        if len(v.get("sources") or []) != len(items):
            raise DerivedConfigError(
                f"{where}: variable '{v.get('name')}' needs one source per item "
                f"({len(items)}), got {len(v.get('sources') or [])}")
        if not _NAME_RE.match(str(v.get("name", ""))):
            raise DerivedConfigError(f"{where}: invalid variable name {v.get('name')!r}")

    sys_cols = [c for c in ("task_id", "profile_status", "date_time") if c in ctx.df.columns]
    keep_cols: list[str] = []
    keep_meta: dict = {}
    for q in d.get("keep") or []:
        m = ctx.meta(q, f"{where} keep")
        keep_cols += [c for c in _question_cols(m) if c in ctx.df.columns and c not in keep_cols]
        keep_meta[q] = m

    var_meta: dict = {}
    for v in variables:
        first = ctx.meta(v["sources"][0], where)
        suffixes = None
        for s in v["sources"]:
            m = ctx.meta(s, where)
            if m.get("answer_type") != first.get("answer_type"):
                raise DerivedConfigError(
                    f"{where}: '{v['name']}' sources mix answer types "
                    f"({first.get('answer_type')} vs {m.get('answer_type')} in '{s}')")
            sfx = sorted(c[len(s):] for c in m.get("rawdata_columns") or [])
            if suffixes is None:
                suffixes = sfx
            elif sfx != suffixes:
                raise DerivedConfigError(
                    f"{where}: '{v['name']}' sources do not have the same columns "
                    f"('{v['sources'][0]}' vs '{s}')")
        vm = _rename_prefix(json.loads(json.dumps(first)), v["sources"][0], v["name"])
        vm["label"] = v["name"]
        if v.get("title"):
            vm["question_i18n"] = _i18n(v["title"])
            vm["title_i18n"] = _i18n(v["title"])
        var_meta[v["name"]] = vm

    frames = []
    for k, it in enumerate(items):
        part = ctx.df[sys_cols + keep_cols].copy()
        part.insert(0, id_name, float(it["code"]))
        filled = pd.Series(False, index=ctx.df.index)
        for v in variables:
            src = v["sources"][k]
            m = ctx.meta(src, where)
            for c in _question_cols(m):
                if c in ctx.df.columns:
                    part[_rename_prefix(c, src, v["name"])] = ctx.df[c].values
                    s = ctx.df[c]
                    if s.dtype == object:
                        s = s.where(s.astype(str).str.strip() != "")
                    filled |= s.notna()
        flt = it.get("filter")
        rows = ctx.mask(flt) if flt else filled
        frames.append(part[rows.values])
    stacked = pd.concat(frames, ignore_index=True)

    md = {k: v for k, v in ctx.metadata.items() if k != "questions"}
    qs: dict = {}
    qs[f"stack_{id_name}"] = {
        "label": id_name, "answer_type": "SA", "position": 0,
        "question_i18n": _i18n(id_cfg.get("title") or id_name),
        "title_i18n": _i18n(id_cfg.get("title")) if id_cfg.get("title") else None,
        "choices_i18n": {str(it["code"]): _i18n(it.get("label", it["code"])) for it in items},
        "rawdata_columns": [id_name],
    }
    for q, m in keep_meta.items():
        qs[f"keep_{q}"] = m
    for i, (name, vm) in enumerate(var_meta.items(), 1):
        vm = dict(vm)
        vm["position"] = 10_000 + i
        qs[f"stack_{name}"] = vm
    md["questions"] = qs
    md["stack"] = {"name": d["name"], "id": id_name, "n_items": len(items)}
    logger.info("%s: stacked dataset '%s' — %d rows (%d respondents × %d items, empty dropped)",
                where, d["name"], len(stacked), len(ctx.df), len(items))
    return stacked, md


# ── ft_coded.csv (Workflow C / coder codeframe) → MA questions "<Q>_OE" ─────────

FT_CODED_FILE = "ft_coded.csv"
_FT_COL_RE = re.compile(r"^(.+)_c(\d+)$")


def load_ft_coded(df: pd.DataFrame, metadata: dict, data_dir: "str | Path") \
        -> "tuple[pd.DataFrame, dict]":
    """Add every coded FT question of ``data_dir/ft_coded.csv`` as an MA
    question labelled ``<Q>_OE`` (columns ``<Q>_OE_<code>``), labels from
    ``ft_codelist_<Q>.json``. Respondents not in the file stay empty (not
    asked). Returns inputs unchanged when the file does not exist."""
    data_dir = Path(data_dir)
    path = data_dir / FT_CODED_FILE
    if not path.exists():
        return df, metadata
    coded = pd.read_csv(path, dtype={"resp_id": str}, encoding="utf-8-sig")
    if "resp_id" not in coded.columns:
        raise DerivedConfigError(f"{path}: missing 'resp_id' column")
    if "task_id" not in df.columns:
        raise DerivedConfigError(f"{path}: rawdata has no task_id to match resp_id")
    coded = coded.drop_duplicates("resp_id", keep="last").set_index("resp_id")
    groups: dict[str, list[tuple[str, str]]] = {}
    for c in coded.columns:
        m = _FT_COL_RE.match(c)
        if m:
            groups.setdefault(m.group(1), []).append((m.group(2), c))
    if not groups:
        return df, metadata

    md = json.loads(json.dumps(metadata))
    md.setdefault("questions", {})
    labels = {q.get("label") for q in md["questions"].values()}
    positions = [q.get("position") for q in md["questions"].values()
                 if isinstance(q.get("position"), (int, float))]
    pos = int(max(positions, default=0)) + 500
    ids = df["task_id"].astype(str)
    matched = ids.isin(coded.index)
    if not matched.any():
        logger.warning("%s: no resp_id matches rawdata task_id — coded FT not added", path)
        return df, metadata
    new_cols: dict = {}
    for q, members in groups.items():
        name = f"{q}_OE"
        if name in labels:
            raise DerivedConfigError(f"{path}: '{name}' already exists in metadata")
        members.sort(key=lambda t: int(t[0]))
        cl_path = data_dir / f"ft_codelist_{q}.json"
        cl = {}
        title = None
        if cl_path.exists():
            cj = json.loads(cl_path.read_text(encoding="utf-8"))
            cl = {str(e["code"]): e.get("label", e["code"]) for e in cj.get("codes", [])}
            title = cj.get("label")
        src_meta = next((m for m in md["questions"].values() if m.get("label") == q), {})
        qi = _i18n(title) if title else dict(src_meta.get("question_i18n") or {"vi": q, "en": q})
        cols = []
        for code, c in members:
            col = f"{name}_{code}"
            v = ids.map(pd.to_numeric(coded[c], errors="coerce"))
            new_cols[col] = v.where(matched)
            cols.append(col)
        md["questions"][f"ft_{name}"] = {
            "label": name, "answer_type": "MA", "position": pos,
            "question_i18n": qi, "title_i18n": src_meta.get("title_i18n"),
            "choices_i18n": {code: _i18n(cl.get(code, f"Code {code}")) for code, _ in members},
            "rawdata_columns": cols, "derived": {"op": "ft_coded"},
        }
        pos += 1
    clash = [c for c in new_cols if c in df.columns]
    if clash:
        raise DerivedConfigError(f"{path}: column(s) {clash[:5]} already exist in rawdata")
    logger.info("ft_coded.csv: %d coded FT question(s) added as <Q>_OE (%d/%d respondents matched)",
                len(groups), int(matched.sum()), len(df))
    return pd.concat([df, pd.DataFrame(new_cols, index=df.index)], axis=1), md


# ── main ──────────────────────────────────────────────────────────────────────

def apply_derived(df: pd.DataFrame, metadata: dict, config: list[dict],
                  datasets_out: "dict | None" = None) -> "tuple[pd.DataFrame, dict]":
    """Return (df + derived columns, metadata + derived questions). Inputs are
    not modified. Raises DerivedConfigError on any invalid definition.

    ``stack`` definitions do not change the main data: each builds a separate
    dataset ``(df, metadata)`` stored in *datasets_out* under its name (a
    table item selects it with ``"dataset": "<name>"``)."""
    if not config:
        return df, metadata
    md = json.loads(json.dumps(metadata))           # deep copy
    md.setdefault("questions", {})
    ctx = _Ctx(df.copy(), md)
    positions = [q.get("position") for q in md["questions"].values()
                 if isinstance(q.get("position"), (int, float))]
    next_pos = int(max(positions, default=0)) + 1000

    for i, d in enumerate(config, 1):
        name = str(d.get("name", ""))
        where = f"derived.json #{i} ({name or '?'})"
        if not _NAME_RE.match(name):
            raise DerivedConfigError(
                f"{where}: 'name' must start with a letter and use only letters, digits, _")
        op = d.get("op")
        if op not in OPS:
            raise DerivedConfigError(f"{where}: 'op' must be one of {list(OPS)}, got {op!r}")
        if op == "stack":
            if datasets_out is not None and name in datasets_out:
                raise DerivedConfigError(f"{where}: dataset '{name}' defined twice")
            sdf, smd = _build_stack(d, ctx, where)
            if datasets_out is not None:
                datasets_out[name] = (sdf, smd)
            continue
        if name in ctx.q_meta or name in ctx.df.columns:
            raise DerivedConfigError(f"{where}: '{name}' already exists in rawdata/metadata")

        cols, qmeta = _OP_FN[op](d, ctx, where)
        clash = [c for c in cols if c in ctx.df.columns]
        if clash:
            raise DerivedConfigError(f"{where}: column(s) {clash} already exist in rawdata")
        ctx.df = pd.concat([ctx.df, pd.DataFrame(cols, index=ctx.df.index)], axis=1)

        title = _i18n(d.get("title") or name)
        entry = {
            "label": name,
            "answer_type": qmeta["answer_type"],
            "position": next_pos,
            "question_i18n": title,
            "title_i18n": title if d.get("title") else None,
            "choices_i18n": qmeta["choices_i18n"],
            "rawdata_columns": qmeta["rawdata_columns"],
            "derived": {"op": op},
        }
        if d.get("scale_class"):
            entry["scale_class"] = d["scale_class"]
        if qmeta.get("weight_info"):
            entry["weight_info"] = qmeta["weight_info"]
        md["questions"][f"derived_{name}"] = entry
        next_pos += 1
        ctx.refresh()
        n_valid = int(pd.DataFrame(cols).notna().any(axis=1).sum())
        logger.info("derived %s (%s → %s): %d respondent(s) with a value",
                    name, op, qmeta["answer_type"], n_valid)

    return ctx.df, md
