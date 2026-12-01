"""Advanced analysis methods — numpy/scipy only (no extra dependency).

Every function takes already-prepared numeric data (pandas objects) plus an
optional weight Series and returns plain DataFrames / dicts; reading the
config, filtering and writing xlsx is done in analysis_step.py.
"""
from __future__ import annotations

import numpy as np
import pandas as pd
from scipy import stats


# ── helpers ───────────────────────────────────────────────────────────────────

def _w(w: "pd.Series | None", idx) -> np.ndarray:
    return np.ones(len(idx)) if w is None else w.loc[idx].to_numpy(dtype=float)


def wmean(x: pd.Series, w: "pd.Series | None" = None) -> float:
    x = pd.to_numeric(x, errors="coerce").dropna()
    if len(x) == 0:
        return float("nan")
    ww = _w(w, x.index)
    return float((ww * x.to_numpy(float)).sum() / ww.sum()) if ww.sum() > 0 else float("nan")


def _zscore(a: np.ndarray, w: np.ndarray) -> np.ndarray:
    m = (w[:, None] * a).sum(0) / w.sum()
    sd = np.sqrt((w[:, None] * (a - m) ** 2).sum(0) / w.sum())
    sd[sd == 0] = 1.0
    return (a - m) / sd


# ── penalty / JAR ─────────────────────────────────────────────────────────────

def penalty(ol: pd.Series, jars: "list[dict]", w: "pd.Series | None" = None,
            min_pct: float = 0.2) -> pd.DataFrame:
    """Penalty (mean-drop) analysis.

    *jars*: [{"name", "label", "x": Series, "jar": codes, "groups": [{"label", "codes"}]}]
    For each non-JAR group: % of the JAR base, mean overall liking in the group,
    penalty = mean(OL | JAR) - mean(OL | group), weighted penalty = % × penalty.
    ``flag`` marks groups with % ≥ min_pct and penalty > 0 (the usual action rule)."""
    rows = []
    for j in jars:
        x = pd.to_numeric(j["x"], errors="coerce")
        ok = x.notna() & ol.notna()
        base_w = _w(w, x[ok].index).sum()
        jar_m = x[ok].isin(j["jar"])
        ol_jar = wmean(ol[ok][jar_m], w)
        for g in j["groups"]:
            gm = x[ok].isin(g["codes"])
            n = int(gm.sum())
            pct = _w(w, x[ok][gm].index).sum() / base_w if base_w else float("nan")
            ol_g = wmean(ol[ok][gm], w)
            pen = ol_jar - ol_g if n else float("nan")
            rows.append({
                "attribute": j["name"], "label": j.get("label", j["name"]), "group": g["label"],
                "base": int(ok.sum()), "n_group": n, "pct_group": pct,
                "mean_ol_jar": ol_jar, "mean_ol_group": ol_g, "penalty": pen,
                "weighted_penalty": pct * pen if n else float("nan"),
                "flag": bool(n and pct >= min_pct and pen > 0),
            })
        rows.append({"attribute": j["name"], "label": j.get("label", j["name"]), "group": "JAR",
                     "base": int(ok.sum()), "n_group": int(jar_m.sum()),
                     "pct_group": _w(w, x[ok][jar_m].index).sum() / base_w if base_w else np.nan,
                     "mean_ol_jar": ol_jar, "mean_ol_group": ol_jar, "penalty": 0.0,
                     "weighted_penalty": 0.0, "flag": False})
    return pd.DataFrame(rows)


# ── PSM (Van Westendorp) ──────────────────────────────────────────────────────

PSM_KEYS = ("too_cheap", "cheap", "expensive", "too_expensive")


def psm(prices: pd.DataFrame, w: "pd.Series | None" = None, remove_outlier: bool = True,
        outlier_k: float = 1.5, outlier_scale: str = "raw") -> dict:
    """Van Westendorp PSM on a frame with columns PSM_KEYS (already validated:
    too_cheap < cheap < expensive < too_expensive).

    Curves at each observed price p (weighted shares):
    too_cheap(p) = share(too_cheap ≥ p), cheap(p) = share(cheap ≥ p),
    expensive(p) = share(expensive ≤ p), too_expensive(p) = share(too_expensive ≤ p).
    Points (first crossing, linear interpolation):
    PMC = too_cheap × expensive, OPP = too_cheap × too_expensive,
    IDP = cheap × expensive, PME = cheap × too_expensive."""
    df = prices[list(PSM_KEYS)].astype(float)
    n_in = len(df)
    removed = 0
    if remove_outlier and n_in:
        sc = np.log(df) if outlier_scale == "log" else df
        q1, q3 = sc.quantile(.25), sc.quantile(.75)
        iqr = q3 - q1
        out = ((sc < q1 - outlier_k * iqr) | (sc > q3 + outlier_k * iqr)).any(axis=1)
        removed = int(out.sum())
        df = df[~out]
    ww = _w(w, df.index)
    tot = ww.sum()
    grid = np.unique(df.to_numpy().ravel())
    cur = pd.DataFrame({"price": grid})
    for k in PSM_KEYS:
        v = df[k].to_numpy()
        if k in ("too_cheap", "cheap"):
            cur[k] = [(ww[v >= p]).sum() / tot for p in grid]
        else:
            cur[k] = [(ww[v <= p]).sum() / tot for p in grid]

    def cross(a: str, b: str):
        d = (cur[a] - cur[b]).to_numpy()
        x = cur["price"].to_numpy()
        for i in range(len(d)):
            if d[i] == 0:
                return float(x[i])
            if i + 1 < len(d) and np.sign(d[i]) != np.sign(d[i + 1]) and d[i + 1] != 0:
                return float(x[i] - d[i] * (x[i + 1] - x[i]) / (d[i + 1] - d[i]))
        return None

    return {"curves": cur, "n_input": n_in, "n_used": len(df), "n_outliers": removed,
            "PMC": cross("too_cheap", "expensive"), "OPP": cross("too_cheap", "too_expensive"),
            "IDP": cross("cheap", "expensive"), "PME": cross("cheap", "too_expensive")}


# ── correlation ───────────────────────────────────────────────────────────────

CORR_METHODS = ("pearson", "spearman", "kendall")


def _wpearson(a: np.ndarray, b: np.ndarray, w: np.ndarray) -> float:
    ma, mb = np.average(a, weights=w), np.average(b, weights=w)
    cov = np.average((a - ma) * (b - mb), weights=w)
    va, vb = np.average((a - ma) ** 2, weights=w), np.average((b - mb) ** 2, weights=w)
    return float(cov / np.sqrt(va * vb)) if va > 0 and vb > 0 else float("nan")


def correlation(y: pd.Series, xs: "dict[str, pd.Series]", method: str = "pearson",
                w: "pd.Series | None" = None) -> pd.DataFrame:
    """Correlation of each x with y (pairwise deletion). Weighted only for
    pearson; p-value from the unweighted n."""
    rows = []
    for name, x in xs.items():
        ok = y.notna() & x.notna()
        n = int(ok.sum())
        a, b = y[ok].to_numpy(float), x[ok].to_numpy(float)
        r = p = float("nan")
        if n >= 3 and a.std() > 0 and b.std() > 0:
            if method == "pearson":
                r = _wpearson(a, b, _w(w, y[ok].index)) if w is not None else stats.pearsonr(a, b)[0]
                t = r * np.sqrt((n - 2) / max(1e-12, 1 - r * r))
                p = float(2 * stats.t.sf(abs(t), n - 2))
            elif method == "spearman":
                r, p = stats.spearmanr(a, b)
            else:
                r, p = stats.kendalltau(a, b)
        rows.append({"variable": name, "n": n, "r": float(r), "p_value": float(p)})
    return pd.DataFrame(rows)


# ── linear regression (OLS / WLS) ─────────────────────────────────────────────

def regression(y: pd.Series, X: pd.DataFrame, w: "pd.Series | None" = None) -> dict:
    """OLS (WLS when weighted) with listwise deletion. Returns coefficients
    (b, standardized beta, SE, t, p, VIF) and fit stats (n, R², adj R²)."""
    data = pd.concat([y.rename("__y"), X], axis=1).dropna()
    n, k = len(data), X.shape[1]
    if n <= k + 1:
        raise ValueError(f"regression needs more than {k + 1} complete cases, got {n}")
    ww = _w(w, data.index)
    ww = ww * (n / ww.sum())
    yv = data["__y"].to_numpy(float)
    Xv = data[X.columns].to_numpy(float)
    A = np.column_stack([np.ones(n), Xv])
    sw = np.sqrt(ww)
    coef, *_ = np.linalg.lstsq(A * sw[:, None], yv * sw, rcond=None)
    resid = yv - A @ coef
    dof = n - k - 1
    sigma2 = (ww * resid ** 2).sum() / dof
    cov = sigma2 * np.linalg.pinv((A * ww[:, None]).T @ A)
    se = np.sqrt(np.diag(cov))
    t = np.divide(coef, se, out=np.full_like(coef, np.nan), where=se > 0)
    p = 2 * stats.t.sf(np.abs(t), dof)
    ym = np.average(yv, weights=ww)
    sst = (ww * (yv - ym) ** 2).sum()
    r2 = 1 - (ww * resid ** 2).sum() / sst if sst > 0 else float("nan")
    sd_y = np.sqrt(np.average((yv - ym) ** 2, weights=ww))
    sd_x = np.sqrt(np.average((Xv - np.average(Xv, axis=0, weights=ww)) ** 2, axis=0, weights=ww))
    beta = coef[1:] * sd_x / sd_y if sd_y > 0 else np.full(k, np.nan)
    vif = []
    for j in range(k):
        others = np.delete(Xv, j, axis=1)
        if others.shape[1] == 0:
            vif.append(1.0)
            continue
        B = np.column_stack([np.ones(n), others])
        cj, *_ = np.linalg.lstsq(B * sw[:, None], Xv[:, j] * sw, rcond=None)
        rj = Xv[:, j] - B @ cj
        mj = np.average(Xv[:, j], weights=ww)
        sj = (ww * (Xv[:, j] - mj) ** 2).sum()
        r2j = 1 - (ww * rj ** 2).sum() / sj if sj > 0 else 1.0
        vif.append(float(1 / (1 - r2j)) if r2j < 1 else float("inf"))
    tab = pd.DataFrame({
        "variable": ["(Intercept)"] + list(X.columns),
        "b": coef, "beta": [np.nan] + list(beta), "se": se, "t": t, "p_value": p,
        "vif": [np.nan] + vif,
    })
    return {"coefficients": tab, "n": n, "r2": float(r2),
            "adj_r2": float(1 - (1 - r2) * (n - 1) / dof) if dof > 0 else float("nan")}


# ── key driver analysis ───────────────────────────────────────────────────────

QUADRANTS = {(True, True): "Key strength", (True, False): "Priority improvement",
             (False, True): "Secondary strength", (False, False): "Low priority"}


def kda(y: pd.Series, X: pd.DataFrame, performance: "pd.Series | None" = None,
        importance: str = "beta", w: "pd.Series | None" = None) -> pd.DataFrame:
    """Importance (y-axis: standardized beta or correlation with y) vs
    performance (x-axis: given values, default = mean of each driver). Both
    are z-scored across drivers; quadrant from the signs (importance high =
    above average importance)."""
    if importance == "beta":
        imp = regression(y, X, w)["coefficients"].set_index("variable")["beta"].drop("(Intercept)")
    elif importance == "correlation":
        imp = correlation(y, {c: X[c] for c in X.columns}, "pearson", w).set_index("variable")["r"]
    else:
        raise ValueError("importance must be 'beta' or 'correlation'")
    perf = performance if performance is not None else pd.Series(
        {c: wmean(X[c], w) for c in X.columns})
    out = pd.DataFrame({"importance": imp, "performance": perf.reindex(imp.index)})
    for c in ("importance", "performance"):
        v = out[c]
        sd = v.std(ddof=0)
        out[f"{c}_z"] = (v - v.mean()) / sd if sd > 0 else 0.0
    out["quadrant"] = [QUADRANTS[(i >= 0, p >= 0)] for i, p in zip(out["importance_z"], out["performance_z"])]
    return out.reset_index().rename(columns={"index": "variable"})


# ── correspondence analysis ───────────────────────────────────────────────────

def correspondence(table: pd.DataFrame, n_dims: int = 2, n_nearest: int = 3) -> dict:
    """Simple CA by SVD of standardized residuals. *table*: rows × columns of
    counts (e.g. attributes × brands). Principal coordinates for both, inertia
    per dimension, and for each column the nearest rows (Euclidean, map space)."""
    N = table.to_numpy(float)
    keep_r, keep_c = N.sum(1) > 0, N.sum(0) > 0
    table = table.loc[keep_r, keep_c]
    N = table.to_numpy(float)
    if min(N.shape) < 2:
        raise ValueError("correspondence analysis needs at least 2 rows and 2 columns with counts")
    P = N / N.sum()
    r, c = P.sum(1), P.sum(0)
    S = (P - np.outer(r, c)) / np.sqrt(np.outer(r, c))
    U, s, Vt = np.linalg.svd(S, full_matrices=False)
    d = min(n_dims, len(s))
    rows = (U[:, :d] * s[:d]) / np.sqrt(r)[:, None]
    cols = (Vt.T[:, :d] * s[:d]) / np.sqrt(c)[:, None]
    inertia = s ** 2
    dims = [f"Dim {i + 1}" for i in range(d)]
    rdf = pd.DataFrame(rows, index=table.index, columns=dims)
    cdf = pd.DataFrame(cols, index=table.columns, columns=dims)
    near = {}
    for col in cdf.index:
        dist = np.sqrt(((rdf.to_numpy() - cdf.loc[col].to_numpy()) ** 2).sum(1))
        near[col] = list(rdf.index[np.argsort(dist)[:n_nearest]])
    return {"rows": rdf, "cols": cdf, "table": table,
            "inertia": pd.DataFrame({"dimension": [f"Dim {i + 1}" for i in range(len(s))],
                                     "inertia": inertia,
                                     "pct": inertia / inertia.sum() if inertia.sum() else inertia}),
            "nearest": near}


# ── k-means ───────────────────────────────────────────────────────────────────

def _kmeans_once(X: np.ndarray, k: int, rng: np.random.Generator, max_iter: int = 300):
    n = len(X)
    centers = [X[rng.integers(n)]]
    for _ in range(1, k):                                   # k-means++
        d2 = np.min(((X[:, None, :] - np.array(centers)[None]) ** 2).sum(2), axis=1)
        prob = d2 / d2.sum() if d2.sum() > 0 else np.full(n, 1 / n)
        centers.append(X[rng.choice(n, p=prob)])
    C = np.array(centers)
    lab = np.zeros(n, dtype=int)
    for _ in range(max_iter):
        d = ((X[:, None, :] - C[None]) ** 2).sum(2)
        new = d.argmin(1)
        if _ and (new == lab).all():
            break
        lab = new
        for j in range(k):
            if (lab == j).any():
                C[j] = X[lab == j].mean(0)
    inertia = float(((X - C[lab]) ** 2).sum())
    return lab, C, inertia


def kmeans(X: np.ndarray, k: int, n_init: int = 10, seed: int = 42):
    """Best of n_init k-means++ runs (lowest within-cluster sum of squares).
    Labels are renumbered 0..k-1 by cluster size (largest first)."""
    rng = np.random.default_rng(seed)
    best = None
    for _ in range(n_init):
        res = _kmeans_once(X, k, rng)
        if best is None or res[2] < best[2]:
            best = res
    lab, C, inertia = best
    order = np.argsort(-np.bincount(lab, minlength=k), kind="stable")
    remap = np.empty(k, dtype=int)
    remap[order] = np.arange(k)
    return remap[lab], C[order], inertia


def knee(ks: list, wcss: list) -> int:
    """Elbow: point farthest from the line joining the first and last WCSS."""
    x = np.asarray(ks, float)
    y = np.asarray(wcss, float)
    if len(x) < 3:
        return int(x[0])
    xn = (x - x[0]) / (x[-1] - x[0])
    yn = (y - y[-1]) / (y[0] - y[-1]) if y[0] != y[-1] else np.zeros_like(y)
    dist = 1 - xn - yn                       # how far below the chord (convex curve)
    return int(x[int(np.argmax(dist))])


def prepare_cluster_matrix(df: pd.DataFrame, scale: str = "zscore") -> np.ndarray:
    a = df.to_numpy(float)
    if scale == "zscore":
        return _zscore(a, np.ones(len(a)))
    if scale == "none":
        return a
    raise ValueError("scale must be 'zscore' or 'none'")
