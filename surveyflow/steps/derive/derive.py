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
OPS = ("recode", "compute", "count_ma", "combine", "ranking_score")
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


_OP_FN = {"recode": _op_recode, "compute": _op_compute, "count_ma": _op_count_ma,
          "combine": _op_combine, "ranking_score": _op_ranking_score}


# ── main ──────────────────────────────────────────────────────────────────────

def apply_derived(df: pd.DataFrame, metadata: dict, config: list[dict]) \
        -> "tuple[pd.DataFrame, dict]":
    """Return (df + derived columns, metadata + derived questions). Inputs are
    not modified. Raises DerivedConfigError on any invalid definition."""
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
        md["questions"][f"derived_{name}"] = entry
        next_pos += 1
        ctx.refresh()
        n_valid = int(pd.DataFrame(cols).notna().any(axis=1).sum())
        logger.info("derived %s (%s → %s): %d respondent(s) with a value",
                    name, op, qmeta["answer_type"], n_valid)

    return ctx.df, md
