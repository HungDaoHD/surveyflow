"""Advanced analysis — ``analysis/analysis.json`` → ``vX/analysis.xlsx``.

Runs on the same in-memory data as the tables (derived variables, coded FT,
stacked datasets, weights). ``analysis.json`` is a list of analyses:

common keys: "type", "name" (sheet name), "title", "filter" (datatable
filter syntax), "weight" (weight column / weights.csv, like a table),
"dataset" (a stacked dataset from derived.json).

types: penalty, psm, correlation, regression, kda, ca, kmeans — see
CLAUDE.md ("Workflow E — Phân tích nâng cao") for each schema.
"""
from __future__ import annotations

import json
import logging
import re
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference, ScatterChart, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from surveyflow.steps.analysis import methods as M
from surveyflow.steps.table.banner_builder import _ma_col_map, eval_filter

logger = logging.getLogger(__name__)

ANALYSIS_FILE = "analysis.json"
TYPES = ("penalty", "psm", "correlation", "regression", "kda", "ca", "kmeans")
_BOLD = Font(bold=True)
_HDR = PatternFill("solid", fgColor="BDD7EE")
_TITLE = Font(bold=True, size=13, color="1F4E79")


class AnalysisConfigError(ValueError):
    """Invalid analysis.json entry."""


def load_analysis_config(source: "str | Path | list | None") -> list[dict]:
    if source is None:
        return []
    if isinstance(source, list):
        return source
    cfg = json.loads(Path(source).read_text(encoding="utf-8"))
    if isinstance(cfg, dict):
        cfg = cfg.get("analyses", [])
    if not isinstance(cfg, list):
        raise AnalysisConfigError(f"{source}: expected a list of analyses")
    return cfg


# ── data access ───────────────────────────────────────────────────────────────

class _Data:
    def __init__(self, df: pd.DataFrame, metadata: dict, lang: str):
        from surveyflow.steps.export import column_info
        from surveyflow.steps.table.table_step import _build_lookup_maps
        self.df = df
        self.md = metadata
        self.col_map, self.q_meta = _build_lookup_maps(metadata)
        self.info = column_info(metadata, lang)
        self.lang = lang

    def label(self, col: str) -> str:
        return (self.info.get(col) or {}).get("label") or col

    def qtitle(self, q: str) -> str:
        m = self.q_meta.get(q) or {}
        t = m.get("title_i18n") or m.get("question_i18n") or {}
        return (t.get(self.lang) or t.get("en") or t.get("vi") or q) if isinstance(t, dict) else str(t)

    def expand(self, ref: str, where: str) -> "list[str]":
        """Column(s) behind a reference: a df column, or a question label
        (SA/NUM → 1 column, MA → its 0/1 columns, matrix → its row columns,
        multiplenumber → its category columns)."""
        if ref in self.df.columns:
            return [ref]
        m = self.q_meta.get(ref)
        if not m:
            raise AnalysisConfigError(f"{where}: no column or question named '{ref}'")
        atype = m.get("answer_type")
        cols = m.get("rawdata_columns") or []
        if atype in ("MA", "multiplenumber"):
            cols = list(_ma_col_map(cols).values())
        elif atype in ("Matrix_SA", "Matrix_NUM"):
            cols = [c for sq in (m.get("sub_questions") or {}).values()
                    for c in (sq.get("rawdata_columns") or [])[:1]] or cols
        cols = [c for c in cols if c in self.df.columns]
        if not cols:
            raise AnalysisConfigError(f"{where}: '{ref}' has no column in the data")
        return cols

    def num(self, col: str) -> pd.Series:
        return pd.to_numeric(self.df[col], errors="coerce")

    def frame(self, refs: "list[str]", where: str) -> pd.DataFrame:
        cols: list[str] = []
        for r in refs:
            cols += [c for c in self.expand(r, where) if c not in cols]
        return pd.DataFrame({c: self.num(c) for c in cols})

    def y(self, refs, where: str) -> pd.Series:
        refs = [refs] if isinstance(refs, str) else list(refs or [])
        if not refs:
            raise AnalysisConfigError(f"{where}: 'y' is required")
        f = self.frame(refs, where)
        return f.mean(axis=1) if f.shape[1] > 1 else f.iloc[:, 0]


# ── runners: each returns (blocks, info) ──────────────────────────────────────
# a block = ("table", title, DataFrame) | ("chart", kind, payload)

def _run_penalty(a: dict, d: _Data, w, where):
    ol = d.y(a.get("overall"), f"{where} overall")
    attrs = a.get("attributes") or []
    if not attrs:
        raise AnalysisConfigError(f"{where}: 'attributes' is required")
    jars = []
    for at in attrs:
        q = at.get("question")
        col = d.expand(q, where)[0]
        jar = at.get("jar")
        if jar is None:
            raise AnalysisConfigError(f"{where}: attribute '{q}' needs 'jar' (JAR code list)")
        jar = [float(c) for c in (jar if isinstance(jar, list) else [jar])]
        groups = at.get("groups")
        if not groups:
            codes = sorted(float(c) for c in ((d.q_meta.get(q) or {}).get("choices_i18n") or {})
                           if float(c) not in (98, 99))
            lo = [c for c in codes if c < min(jar)]
            hi = [c for c in codes if c > max(jar)]
            groups = [g for g in ({"label": "Too little", "codes": lo},
                                  {"label": "Too much", "codes": hi}) if g["codes"]]
        jars.append({"name": q, "label": at.get("label") or d.qtitle(q), "x": d.num(col),
                     "jar": jar, "groups": [{"label": g["label"],
                                             "codes": [float(c) for c in g["codes"]]} for g in groups]})
    by = a.get("by")
    min_pct = float(a.get("min_pct", 0.2))
    if not by:
        res = M.penalty(ol, jars, w, min_pct)
        return [("table", "Penalty", res)], {"n": int(ol.notna().sum())}
    bcol = d.expand(by, where)[0]
    bx = d.num(bcol)
    ch = (d.q_meta.get(by) or {}).get("choices_i18n") or {}
    blocks = []
    for code in sorted(bx.dropna().unique()):
        m = bx == code
        sub = [{**j, "x": j["x"][m]} for j in jars]
        res = M.penalty(ol[m], sub, None if w is None else w[m], min_pct)
        lab = ch.get(str(int(code)) if float(code).is_integer() else str(code)) or {}
        name = (lab.get(d.lang) or lab.get("en") or lab.get("vi")) if isinstance(lab, dict) else None
        blocks.append(("table", f"{by} = {name or code}", res))
    return blocks, {"n": int(ol.notna().sum())}


def _run_psm(a: dict, d: _Data, w, where):
    cols = {k: d.expand(a.get(k) or "", f"{where} {k}")[0] if a.get(k) else None for k in M.PSM_KEYS}
    missing = [k for k, v in cols.items() if not v]
    if missing:
        raise AnalysisConfigError(f"{where}: psm needs {list(M.PSM_KEYS)}, missing {missing}")
    pr = pd.DataFrame({k: d.num(c) for k, c in cols.items()})
    valid = ((pr["too_cheap"] < pr["cheap"]) & (pr["cheap"] < pr["expensive"])
             & (pr["expensive"] < pr["too_expensive"]))
    if a.get("outlier_scale") == "log":
        valid &= pr["too_cheap"] > 0
    answered = pr.notna().any(axis=1)
    bad = answered & ~valid
    if bad.any():
        ids = (d.df.loc[bad[bad].index, "task_id"].astype(str).tolist()[:10]
               if "task_id" in d.df.columns else bad[bad].index.tolist()[:10])
        msg = (f"{where}: {int(bad.sum())} respondent(s) do not answer "
               f"too_cheap < cheap < expensive < too_expensive (e.g. task_id {ids})")
        if a.get("invalid", "error") == "error":
            raise AnalysisConfigError(msg + " — fix the data, exclude them with 'filter', "
                                            "or set \"invalid\": \"drop\"")
        logger.warning("%s — dropped", msg)
    pr = pr[valid]
    res = M.psm(pr, None if w is None else w[pr.index], bool(a.get("remove_outlier", True)),
                float(a.get("outlier_k", 1.5)), a.get("outlier_scale", "raw"))
    points = pd.DataFrame({
        "point": ["Point of Marginal Cheapness (PMC)", "Optimal Price Point (OPP)",
                  "Indifference Price Point (IDP)", "Point of Marginal Expensiveness (PME)"],
        "price": [res["PMC"], res["OPP"], res["IDP"], res["PME"]]})
    counts = pd.DataFrame({"item": ["answered", "invalid order", "outliers removed", "used"],
                           "n": [int(answered.sum()), int(bad.sum()), res["n_outliers"], res["n_used"]]})
    return ([("table", "Price points", points), ("table", "Respondents", counts),
             ("table", "Cumulative curves", res["curves"]), ("chart", "psm", res["curves"])],
            {"n": res["n_used"]})


def _run_corr(a: dict, d: _Data, w, where):
    method = a.get("method", "pearson")
    if method not in M.CORR_METHODS:
        raise AnalysisConfigError(f"{where}: method must be one of {M.CORR_METHODS}")
    y = d.y(a.get("y"), where)
    X = d.frame(a.get("x") or [], where)
    res = M.correlation(y, {c: X[c] for c in X.columns}, method, w)
    res.insert(1, "label", [d.label(c) for c in res["variable"]])
    return [("table", f"Correlation ({method}) with {', '.join(_as_list(a.get('y')))}", res)], \
        {"n": int(y.notna().sum())}


def _run_reg(a: dict, d: _Data, w, where):
    y = d.y(a.get("y"), where)
    X = d.frame(a.get("x") or [], where)
    res = M.regression(y, X, w)
    tab = res["coefficients"]
    tab.insert(1, "label", [d.label(c) if c != "(Intercept)" else "" for c in tab["variable"]])
    fit = pd.DataFrame({"stat": ["n", "R²", "Adjusted R²"],
                        "value": [res["n"], res["r2"], res["adj_r2"]]})
    return [("table", "Model fit", fit), ("table", "Coefficients", tab)], {"n": res["n"]}


def _run_kda(a: dict, d: _Data, w, where):
    y = d.y(a.get("y"), where)
    X = d.frame(a.get("x") or [], where)
    perf = None
    if a.get("performance"):
        P = d.frame(a["performance"], where)
        if P.shape[1] != X.shape[1]:
            raise AnalysisConfigError(f"{where}: 'performance' must have one column per driver "
                                      f"({X.shape[1]}), got {P.shape[1]}")
        perf = pd.Series([M.wmean(P[c], w) for c in P.columns], index=X.columns)
    res = M.kda(y, X, perf, a.get("importance", "beta"), w)
    res.insert(1, "label", [d.label(c) for c in res["variable"]])
    return [("table", "Key drivers", res), ("chart", "kda", res)], {"n": int(y.notna().sum())}


def _run_ca(a: dict, d: _Data, w, where):
    if a.get("matrix"):
        q = a["matrix"]
        m = d.q_meta.get(q) or {}
        if m.get("answer_type") != "Matrix_MA":
            raise AnalysisConfigError(f"{where}: 'matrix' must be a Matrix_MA question (brand × attribute)")
        ch = m.get("choices_i18n") or {}
        cols_lbl = {k: _txt(v, d.lang, k) for k, v in (ch.get("columns") or {}).items()}
        data = {}
        for sq in (m.get("sub_questions") or {}).values():
            brand = _txt(sq.get("row_label"), d.lang, sq.get("label", ""))
            cm = _ma_col_map(sq.get("rawdata_columns") or [])
            data[brand] = {cols_lbl.get(code, code): _wcount(d.num(col) == 1, w)
                           for code, col in cm.items() if col in d.df.columns}
        table = pd.DataFrame(data).fillna(0)          # attributes × brands
    else:
        brand, attrs = a.get("brand"), a.get("attributes")
        if not brand or not attrs:
            raise AnalysisConfigError(f"{where}: ca needs 'matrix' or 'brand' + 'attributes'")
        b = d.num(d.expand(brand, where)[0])
        bch = (d.q_meta.get(brand) or {}).get("choices_i18n") or {}
        acols = d.expand(attrs, where) if isinstance(attrs, str) else d.frame(attrs, where).columns
        data = {}
        for code in sorted(b.dropna().unique()):
            key = str(int(code)) if float(code).is_integer() else str(code)
            bl = _txt(bch.get(key), d.lang, key)
            data[bl] = {d.label(c).split(" — ")[-1]: _wcount((b == code) & (d.num(c) == 1), w)
                        for c in acols}
        table = pd.DataFrame(data).fillna(0)
    res = M.correspondence(table, int(a.get("dims", 2)), int(a.get("nearest", 3)))
    rows = res["rows"].assign(type="Attribute")
    cols = res["cols"].assign(type="Brand")
    coords = pd.concat([cols, rows]).reset_index().rename(columns={"index": "point"})
    near = pd.DataFrame({"brand": list(res["nearest"]),
                         "nearest attributes": [", ".join(v) for v in res["nearest"].values()]})
    return ([("table", "Inertia", res["inertia"]), ("table", "Coordinates", coords),
             ("table", "Nearest attributes", near),
             ("table", "Contingency table", res["table"].reset_index().rename(columns={"index": "attribute"})),
             ("chart", "ca", coords)], {"n": int(len(d.df))})


def _run_kmeans(a: dict, d: _Data, w, where):
    X = d.frame(a.get("x") or [], where)
    if a.get("fillna") is not None:
        X = X.fillna(float(a["fillna"]))
    X = X.dropna()
    if len(X) < 10:
        raise AnalysisConfigError(f"{where}: k-means needs at least 10 complete cases, got {len(X)}")
    Z = M.prepare_cluster_matrix(X, a.get("scale", "zscore"))
    seed = int(a.get("seed", 42))
    max_k = int(a.get("max_k", 8))
    ks = list(range(2, max(3, max_k) + 1))
    wcss = [M.kmeans(Z, k, seed=seed)[2] for k in ks]
    k = a.get("k", "auto")
    k = M.knee(ks, wcss) if k == "auto" else int(k)
    lab, _, _ = M.kmeans(Z, k, seed=seed)
    seg = pd.Series(lab + 1, index=X.index)
    prof = X.groupby(seg).mean().T
    prof.columns = [f"Cluster {c}" for c in prof.columns]
    prof.insert(0, "Total", X.mean())
    prof.insert(0, "label", [d.label(c) for c in prof.index])
    size = seg.value_counts().sort_index()
    sizes = pd.DataFrame({"cluster": [f"Cluster {c}" for c in size.index], "n": size.values,
                          "pct": size.values / size.sum()})
    elbow = pd.DataFrame({"k": ks, "wcss": wcss})
    return ([("table", "Cluster sizes", sizes), ("table", "Profile (mean of each variable)",
                                                  prof.reset_index().rename(columns={"index": "variable"})),
             ("table", f"Elbow (chosen k = {k})", elbow), ("chart", "elbow", elbow)],
            {"n": len(X), "k": k})


_RUNNERS = {"penalty": _run_penalty, "psm": _run_psm, "correlation": _run_corr,
            "regression": _run_reg, "kda": _run_kda, "ca": _run_ca, "kmeans": _run_kmeans}


def _txt(v, lang, fallback=""):
    if isinstance(v, dict):
        return v.get(lang) or v.get("en") or v.get("vi") or fallback
    return v or fallback


def _as_list(v):
    return [v] if isinstance(v, str) else list(v or [])


def _wcount(mask: pd.Series, w) -> float:
    mask = mask.fillna(False)
    return float(mask.sum()) if w is None else float(w[mask].sum())


# ── xlsx ──────────────────────────────────────────────────────────────────────

def _write_table(ws, r: int, title: str, df: pd.DataFrame) -> "tuple[int, int, int]":
    ws.cell(r, 1, title).font = _BOLD
    r += 1
    for j, c in enumerate(df.columns, 1):
        cell = ws.cell(r, j, str(c))
        cell.font, cell.fill = _BOLD, _HDR
    first = r + 1
    for i, row in enumerate(df.itertuples(index=False), first):
        for j, v in enumerate(row, 1):
            if isinstance(v, (np.floating, float)):
                v = None if pd.isna(v) else float(v)
            elif isinstance(v, np.integer):
                v = int(v)
            elif isinstance(v, (np.bool_, bool)):
                v = bool(v)
            cell = ws.cell(i, j, v)
            if isinstance(v, float):
                name = str(df.columns[j - 1]).lower()
                cell.number_format = "0.0%" if name.startswith("pct") or name in (
                    "too_cheap", "cheap", "expensive", "too_expensive") else "0.000"
    for j in range(1, len(df.columns) + 1):
        ws.column_dimensions[get_column_letter(j)].width = max(
            ws.column_dimensions[get_column_letter(j)].width or 0, 14)
    return first, first + len(df) - 1, r + len(df) + 2


def _scatter(ws, anchor: str, first: int, last: int, xcol: int, ycol: int, namecol: int, title: str,
             xt: str, yt: str):
    ch = ScatterChart()
    ch.title, ch.style, ch.legend = title, 13, None
    ch.x_axis.title, ch.y_axis.title = xt, yt
    ch.height, ch.width = 12, 20
    for r in range(first, last + 1):
        s = Series(Reference(ws, min_col=ycol, min_row=r), Reference(ws, min_col=xcol, min_row=r),
                   title_from_data=False)
        s.tx = SeriesLabel(v=str(ws.cell(r, namecol).value))
        s.marker.symbol = "circle"
        s.graphicalProperties.line.noFill = True
        s.dLbls = DataLabelList()
        s.dLbls.showSerName = True
        s.dLbls.showVal = False
        ch.series.append(s)
    ws.add_chart(ch, anchor)


def _write_analysis(ws, a: dict, blocks, info: dict) -> None:
    ws.cell(1, 1, a.get("title") or a["name"]).font = _TITLE
    meta = [("Type", a["type"]), ("Filter", json.dumps(a.get("filter"), ensure_ascii=False)
                                  if a.get("filter") else "No filter"),
            ("Weight", a.get("weight") or "Unweighted"), ("Dataset", a.get("dataset") or "main"),
            ("n", info.get("n"))]
    for i, (k, v) in enumerate(meta, 2):
        ws.cell(i, 1, k).font = _BOLD
        ws.cell(i, 2, v)
    r = len(meta) + 3
    pos: dict = {}
    for b in blocks:
        if b[0] == "table":
            first, last, r = _write_table(ws, r, b[1], b[2])
            pos[b[1]] = (first, last, list(b[2].columns))
    anchor = f"{get_column_letter(len(max((p[2] for p in pos.values()), key=len)) + 2)}2" if pos else "H2"
    for b in blocks:
        if b[0] != "chart":
            continue
        kind = b[1]
        if kind == "psm":
            first, last, cols = pos["Cumulative curves"]
            ch = LineChart()
            ch.title, ch.height, ch.width = "Van Westendorp PSM", 12, 20
            data = Reference(ws, min_col=2, max_col=5, min_row=first - 1, max_row=last)
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
            ws.add_chart(ch, anchor)
        elif kind == "kda":
            first, last, cols = pos["Key drivers"]
            _scatter(ws, anchor, first, last, cols.index("performance_z") + 1,
                     cols.index("importance_z") + 1, cols.index("label") + 1,
                     "Key driver analysis", "Performance (z)", "Importance (z)")
        elif kind == "ca":
            first, last, cols = pos["Coordinates"]
            _scatter(ws, anchor, first, last, cols.index("Dim 1") + 1, cols.index("Dim 2") + 1,
                     cols.index("point") + 1, "Correspondence map", "Dim 1", "Dim 2")
        elif kind == "elbow":
            first, last, cols = next(v for k, v in pos.items() if k.startswith("Elbow"))
            ch = LineChart()
            ch.title, ch.height, ch.width = "Elbow (WCSS)", 10, 16
            ch.add_data(Reference(ws, min_col=2, min_row=first - 1, max_row=last), titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
            ws.add_chart(ch, anchor)


def _sheet_name(name: str, used: set) -> str:
    base = re.sub(r"[\[\]\*\?/\\:]", "_", name)[:31] or "Analysis"
    n, k = base, 1
    while n.lower() in used:
        k += 1
        n = f"{base[:28]}_{k}"
    used.add(n.lower())
    return n


# ── main ──────────────────────────────────────────────────────────────────────

def run_analyses(df: pd.DataFrame, metadata: dict, config: list[dict], out_path: "str | Path",
                 data_dir: "str | Path | None" = None, datasets: "dict | None" = None,
                 lang: str = "vi") -> dict:
    """Run every analysis of *config* and write one xlsx (an "Index" sheet
    plus one sheet per analysis). Returns {name: {"blocks", "info"}}."""
    from surveyflow.steps.table.table_generator import WEIGHT_COL
    from surveyflow.steps.table.table_step import _attach_weight

    datasets = datasets or {}
    results: dict = {}
    names: set = set()
    for i, a in enumerate(config, 1):
        t = a.get("type")
        where = f"analysis.json #{i} ({a.get('name', t)})"
        if t not in TYPES:
            raise AnalysisConfigError(f"{where}: 'type' must be one of {list(TYPES)}, got {t!r}")
        if not a.get("name"):
            raise AnalysisConfigError(f"{where}: 'name' is required")
        if a["name"] in names:
            raise AnalysisConfigError(f"{where}: duplicate name")
        names.add(a["name"])
        if a.get("dataset"):
            if a["dataset"] not in datasets:
                raise AnalysisConfigError(f"{where}: dataset '{a['dataset']}' not found "
                                          f"(define it with \"op\": \"stack\" in derived.json)")
            sdf, smd = datasets[a["dataset"]]
        else:
            sdf, smd = df, metadata
        dd = _Data(sdf, smd, lang)
        if a.get("filter"):
            mask = eval_filter(sdf, a["filter"], dd.q_meta, dd.col_map).fillna(False).astype(bool)
            sdf = sdf[mask]
            dd = _Data(sdf, smd, lang)
        w = None
        if a.get("weight"):
            sdf = _attach_weight(sdf, a["weight"], str(data_dir) if data_dir else None, where)
            dd = _Data(sdf, smd, lang)
            w = sdf[WEIGHT_COL]
        logger.info("%s: %s on %d respondent(s)", where, t, len(sdf))
        blocks, info = _RUNNERS[t](a, dd, w, where)
        results[a["name"]] = {"type": t, "blocks": blocks, "info": info, "cfg": a}

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    idx = wb.active
    idx.title = "Index"
    idx.cell(1, 1, "Analyses").font = _TITLE
    for j, h in enumerate(["Sheet", "Type", "Title", "n"], 1):
        c = idx.cell(3, j, h)
        c.font, c.fill = _BOLD, _HDR
    used = {"index"}
    for r, (name, res) in enumerate(results.items(), 4):
        sn = _sheet_name(name, used)
        ws = wb.create_sheet(sn)
        _write_analysis(ws, res["cfg"], res["blocks"], res["info"])
        c = idx.cell(r, 1, sn)
        c.hyperlink = f"#'{sn}'!A1"
        c.font = Font(color="0563C1", underline="single")
        idx.cell(r, 2, res["type"])
        idx.cell(r, 3, res["cfg"].get("title") or "")
        idx.cell(r, 4, res["info"].get("n"))
    for col, wdt in zip("ABCD", (24, 14, 50, 8)):
        idx.column_dimensions[col].width = wdt
    wb.save(out_path)
    logger.info("analysis → %s (%d analyses)", out_path, len(results))
    return results
