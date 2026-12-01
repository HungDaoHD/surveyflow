"""Export respondent data: SPSS .sav + xlsx by code + xlsx by label.

Output (in the version folder, e.g. ``output/SURVEY/v3/``):

* ``data.sav``        — variable labels + value labels (needs ``pyreadstat``,
                        ``pip install surveyflow[spss]``; skipped with a
                        warning when it is not installed)
* ``data_code.xlsx``  — sheet "Data" (codes) + sheet "Variables" (name, SPSS
                        name, type, label, value labels)
* ``data_label.xlsx`` — same data with codes replaced by their labels

The data is whatever the pipeline holds in memory, so derived variables
(``derived.json``) and coded FT (``ft_coded.csv``) are included.
"""
from __future__ import annotations

import logging
import re
from pathlib import Path

import pandas as pd

from surveyflow.steps.table.banner_builder import _ma_col_map

logger = logging.getLogger(__name__)

_SPSS_BAD = re.compile(r"[^A-Za-z0-9_.@#$]")
_INTERNAL = {"__sf_weight__"}


def _txt(d, lang: str, fallback: str = "") -> str:
    if not d:
        return fallback
    if isinstance(d, str):
        return d
    return d.get(lang) or d.get("en") or d.get("vi") or next((v for v in d.values() if v), fallback)


def column_info(metadata: dict, lang: str = "vi") -> "dict[str, dict]":
    """{rawdata column: {"question", "type", "label", "values": {code: label}}}
    for every column metadata knows about."""
    info: dict[str, dict] = {}

    def put(col, q, atype, label, values=None):
        info.setdefault(col, {"question": q, "type": atype, "label": label,
                              "values": values or {}})

    for m in metadata.get("questions", {}).values():
        q = m.get("label") or ""
        atype = m.get("answer_type", "")
        qtext = _txt(m.get("question_i18n"), lang, q)
        ch = m.get("choices_i18n") or {}
        cols = m.get("rawdata_columns") or []
        if atype in ("SA", "ranking"):
            values = {c: _txt(v, lang, c) for c, v in ch.items()}
            for k, col in enumerate(cols, 1):
                lbl = qtext if atype == "SA" or len(cols) == 1 else f"{qtext} — Rank {k}"
                put(col, q, atype, lbl, values)
        elif atype in ("MA", "multiplenumber"):
            for code, col in _ma_col_map(cols).items():
                put(col, q, atype, f"{qtext} — {_txt(ch.get(code), lang, code)}",
                    {"1": _txt(ch.get(code), lang, code)} if atype == "MA" else None)
        elif atype in ("Matrix_SA", "Matrix_MA", "Matrix_NUM"):
            colch = ch.get("columns", {}) if isinstance(ch, dict) else {}
            for sm in (m.get("sub_questions") or {}).values():
                row = _txt(sm.get("row_label"), lang, sm.get("label", ""))
                scols = sm.get("rawdata_columns") or []
                if atype == "Matrix_MA":
                    for code, col in _ma_col_map(scols).items():
                        put(col, q, atype, f"{qtext} — {row} — {_txt(colch.get(code), lang, code)}",
                            {"1": _txt(colch.get(code), lang, code)})
                else:
                    vals = {c: _txt(v, lang, c) for c, v in colch.items()} \
                        if atype == "Matrix_SA" else None
                    for col in scols:
                        put(col, q, atype, f"{qtext} — {row}", vals)
        else:
            for col in cols:
                put(col, q, atype, qtext)
        for col in m.get("rawdata_other_columns") or []:
            put(col, q, "FT", f"{qtext} — Other")
    return info


def _spss_names(cols: list[str]) -> "dict[str, str]":
    """Valid, unique SPSS variable names (letter first, ≤ 64 bytes)."""
    out: dict[str, str] = {}
    used: set[str] = set()
    for c in cols:
        n = _SPSS_BAD.sub("_", str(c).strip()) or "v"
        if not n[0].isalpha():
            n = "v" + n
        n = n.encode("ascii", "ignore").decode()[:60] or "v"
        base, k = n, 1
        while n.upper() in used:
            k += 1
            n = f"{base[:56]}_{k}"
        used.add(n.upper())
        out[c] = n
    return out


def _num_key(code: str):
    try:
        f = float(code)
        return int(f) if f.is_integer() else f
    except (TypeError, ValueError):
        return code


def export_data(df: pd.DataFrame, metadata: dict, out_dir: "str | Path",
                lang: str = "vi") -> "dict[str, str]":
    """Write data.sav (when pyreadstat is available), data_code.xlsx and
    data_label.xlsx into *out_dir*. Returns {kind: path}."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    df = df[[c for c in df.columns if c not in _INTERNAL]].copy()
    info = column_info(metadata, lang)
    names = _spss_names(list(df.columns))
    paths: dict[str, str] = {}

    # variables sheet
    var_rows = []
    for c in df.columns:
        i = info.get(c, {})
        vals = i.get("values") or {}
        var_rows.append({
            "column": c, "spss_name": names[c], "question": i.get("question", ""),
            "type": i.get("type", ""), "label": i.get("label", ""),
            "values": "; ".join(f"{k}={v}" for k, v in vals.items()),
        })
    var_df = pd.DataFrame(var_rows)

    # labelled copy
    lab = df.copy()
    for c in df.columns:
        vals = (info.get(c) or {}).get("values") or {}
        if not vals:
            continue
        num = pd.to_numeric(df[c], errors="coerce")
        lookup = {float(k): v for k, v in vals.items() if _is_number(k)}
        if (info.get(c) or {}).get("type") in ("MA", "Matrix_MA"):
            lab[c] = num.map({1.0: lookup.get(1.0, "1"), 0.0: ""})     # NaN stays empty
        else:
            mapped = num.map(lookup)
            lab[c] = mapped.where(mapped.notna(), df[c])

    p_code = out_dir / "data_code.xlsx"
    with pd.ExcelWriter(p_code) as xw:
        df.to_excel(xw, sheet_name="Data", index=False)
        var_df.to_excel(xw, sheet_name="Variables", index=False)
    paths["xlsx_code"] = str(p_code)
    p_lab = out_dir / "data_label.xlsx"
    with pd.ExcelWriter(p_lab) as xw:
        lab.to_excel(xw, sheet_name="Data", index=False)
        var_df.to_excel(xw, sheet_name="Variables", index=False)
    paths["xlsx_label"] = str(p_lab)

    try:
        import pyreadstat
    except ImportError:
        logger.warning("pyreadstat not installed — data.sav skipped "
                       "(pip install surveyflow[spss])")
        return paths

    sav = df.rename(columns=names)
    for c in sav.columns:
        if sav[c].dtype == object:
            num = pd.to_numeric(sav[c], errors="coerce")
            filled = sav[c].notna() & (sav[c].astype(str).str.strip() != "")
            if num[filled].notna().all():
                sav[c] = num
            else:
                sav[c] = sav[c].where(sav[c].notna(), "").astype(str)
    col_labels = [str((info.get(c) or {}).get("label") or c)[:255] for c in df.columns]
    value_labels = {}
    for c in df.columns:
        vals = (info.get(c) or {}).get("values") or {}
        if vals and pd.api.types.is_numeric_dtype(sav[names[c]]):
            value_labels[names[c]] = {_num_key(k): str(v)[:120] for k, v in vals.items()
                                      if _is_number(k)}
    p_sav = out_dir / "data.sav"
    pyreadstat.write_sav(sav, str(p_sav), column_labels=col_labels,
                         variable_value_labels=value_labels)
    paths["sav"] = str(p_sav)
    logger.info("data exported: %s", ", ".join(paths.values()))
    return paths


def _is_number(k) -> bool:
    try:
        float(k)
        return True
    except (TypeError, ValueError):
        return False
