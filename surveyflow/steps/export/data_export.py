"""Xuất data respondent: SPSS .sav + xlsx theo code + xlsx theo label.

Vai trò
-------
``Pipeline.run`` gọi ``export_data`` khi chạy với ``--export-data``. Không đọc
file cấu hình JSON nào — mọi thông tin nhãn lấy từ metadata. ``column_info``
còn được analysis step dùng lại để lấy nhãn cột.

Output (trong thư mục version, VD ``output/SURVEY/v3/``):

* ``data.sav``        — variable labels + value labels (cần ``pyreadstat``,
                        ``pip install surveyflow[spss]``; thiếu thì bỏ qua
                        kèm warning)
* ``data_code.xlsx``  — sheet "Data" (code) + sheet "Variables" (tên cột, tên
                        SPSS, loại, label, value labels)
* ``data_label.xlsx`` — cùng data nhưng code được thay bằng label

Data là đúng những gì pipeline đang giữ trong bộ nhớ, nên có cả biến phái
sinh (``derived.json``) và câu FT đã code (``ft_coded.csv``). Cột nội bộ
(``__sf_weight__``) bị bỏ. Lưu ý: file xuất ra chứa dữ liệu respondent.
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
    """Lấy chuỗi từ nhãn ``d`` (dict i18n hoặc chuỗi).

    Parameters
    ----------
    d : dict | str | None
        Nhãn. Rỗng → ``fallback``; chuỗi → trả nguyên.
    lang : str
        Ngôn ngữ ưu tiên (``"vi"``/``"en"``); fallback ``en`` → ``vi`` → giá
        trị không rỗng đầu tiên.
    fallback : str, default ""
        Giá trị trả về khi không có nhãn.

    Returns
    -------
    str
        Nhãn.
    """
    if not d:
        return fallback
    if isinstance(d, str):
        return d
    return d.get(lang) or d.get("en") or d.get("vi") or next((v for v in d.values() if v), fallback)


def column_info(metadata: dict, lang: str = "vi") -> "dict[str, dict]":
    """Dựng thông tin nhãn cho mọi cột rawdata mà metadata biết.

    Kết quả: ``{cột rawdata: {"question", "type", "label", "values": {code: label}}}``.
    Cách đặt label: SA → nội dung câu (value labels = choices); ranking →
    "câu — Rank k" (nếu > 1 cột); MA → "câu — choice" (value label "1" =
    choice); multiplenumber → "câu — category" (không value label);
    Matrix_SA/NUM → "câu — row" (Matrix_SA có value labels = columns);
    Matrix_MA → "câu — row — column"; loại khác → nội dung câu; cột "Other"
    (``rawdata_other_columns``) → "câu — Other", type FT. Cột đã có thông tin
    thì giữ bản đầu tiên.

    Gọi bởi ``export_data`` và ``analysis_step._Data``.

    Parameters
    ----------
    metadata : dict
        Metadata đầy đủ (key ``"questions"``).
    lang : str, default "vi"
        Ngôn ngữ nhãn: ``"vi"`` hoặc ``"en"``.

    Returns
    -------
    dict[str, dict]
        Thông tin theo từng cột.
    """
    info: dict[str, dict] = {}

    def put(col, q, atype, label, values=None):
        """Ghi thông tin cột ``col`` (câu ``q``, loại ``atype``, ``label``, ``values``) nếu chưa có."""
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
    """Tạo tên biến SPSS hợp lệ và không trùng cho từng cột (bắt đầu bằng chữ, ≤ 64 byte).

    Ký tự không hợp lệ → ``_`` (VD "Task duration" → "Task_duration"); không
    bắt đầu bằng chữ → thêm tiền tố ``v``; bỏ ký tự non-ASCII, cắt 60 ký tự;
    trùng (không phân biệt hoa/thường) → thêm ``_2``, ``_3``...

    Parameters
    ----------
    cols : list[str]
        Tên cột gốc.

    Returns
    -------
    dict[str, str]
        ``{tên cột gốc: tên SPSS}``.
    """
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
    """Đổi ``code`` (chuỗi) thành số cho value label SPSS: số nguyên → int, số thực → float, không phải số → giữ nguyên."""
    try:
        f = float(code)
        return int(f) if f.is_integer() else f
    except (TypeError, ValueError):
        return code


def export_data(df: pd.DataFrame, metadata: dict, out_dir: "str | Path",
                lang: str = "vi") -> "dict[str, str]":
    """Ghi data.sav (khi có pyreadstat), data_code.xlsx và data_label.xlsx vào *out_dir*.

    Gọi bởi ``Pipeline.run`` khi bật ``export_data``. Bản theo label: cột MA
    / Matrix_MA → 1 = nhãn choice, 0 = rỗng; cột khác → thay code bằng nhãn
    (không có nhãn thì giữ giá trị gốc). Bản .sav: cột text toàn số được đổi
    sang số, còn lại thành chuỗi (trống → ""); variable label cắt 255 ký tự,
    value label (chỉ cột số, code là số) cắt 120 ký tự.

    Parameters
    ----------
    df : pd.DataFrame
        Data cần xuất (cột ``__sf_weight__`` bị bỏ).
    metadata : dict
        Metadata tương ứng (để lấy nhãn qua ``column_info``).
    out_dir : str | Path
        Thư mục đầu ra (tạo nếu chưa có), thường là ``vX/``.
    lang : str, default "vi"
        Ngôn ngữ nhãn: ``"vi"`` hoặc ``"en"``.

    Returns
    -------
    dict[str, str]
        ``{"xlsx_code": path, "xlsx_label": path, "sav": path}`` — không có
        ``"sav"`` khi thiếu pyreadstat.
    """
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
    """True nếu ``k`` chuyển được sang float (dùng để lọc code là số)."""
    try:
        float(k)
        return True
    except (TypeError, ValueError):
        return False
