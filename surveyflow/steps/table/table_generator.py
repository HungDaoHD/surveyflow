"""Tính các block bảng chéo (cross-tabulation) cho data table.

Module này là "lõi tính toán" của table step: nhận danh sách stub entry (từ
``datatable.json``), danh sách cột banner đã dựng sẵn (``BannerColumn`` từ
``banner_builder``), data respondent (``rawdata.csv`` đã lọc theo filter cấp
table) và ``metadata.json``, rồi trả về danh sách block (``StubBlock`` /
``RowGroupBlock`` / ``RankingBlock``) chứa các dòng base / % / group / formula /
NPS / mean / std / ... cho từng cột banner, kèm ký tự sig test.

Hàm public chính là :func:`compute_table` — được ``TableStep`` gọi một lần cho
mỗi table item trong ``datatable.json``; kết quả sau đó được ghi ra
``datatable.xlsx`` và ``chart_data.json`` (qua ``to_dict()`` của từng block).

Hỗ trợ các answer type: ``SA``, ``MA``, ``ranking``, ``NUM``, ``multiplenumber``,
``FT`` (liệt kê giá trị text), ``Matrix_SA`` / ``Matrix_MA`` / ``Matrix_NUM``
(mở rộng theo từng row, paired mode với ``banner_matrix`` / horizontal), cùng
các entry đặc biệt ``row_group``, ``custom_ref``, sub-question ``Q_r{n}`` và
``filter`` cấp stub. Trọng số (weight) được bật ngầm khi df có cột
``WEIGHT_COL``.
"""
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

from surveyflow.steps.table.ft_codes import (
    ft_code_series, ft_render_plan, merge_ft_codes, other_key_codes, other_pool_values,
)

logger = logging.getLogger(__name__)

from surveyflow.steps.table.banner_builder import BannerColumn, _ma_col_map
from surveyflow.steps.table.sig_test import (
    SigOptions, frame_sampler, indicator_sampler, ma_union_sampler, run_sig, value_sampler,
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
    """Kiểm tra mảng ``choices`` của stub entry có dùng format "unified" hay không.

    Trả về True khi mảng ``choices`` chứa ít nhất 1 group entry (nhận diện bằng
    key ``"codes"`` có giá trị là list) hoặc ít nhất 1 entry ``"formula"``.

    Khi True, renderer (:func:`_render_unified_choices_rows`) duyệt mảng theo
    thứ tự, coi entry có ``"codes"`` là dòng tổng hợp group và entry có
    ``"code"`` là metadata của từng code riêng lẻ. Khi False thì dùng đường
    legacy: ``groups`` (cấp stub entry) + ``choices`` dạng từng code
    (sắp thứ tự/ẩn code qua :func:`_resolve_display_codes`). Được gọi trong mọi
    nhánh tính ``"percent"`` của :func:`compute_table` / :func:`_compute_row_group`.

    Parameters
    ----------
    choices_cfg : list[dict]
        Giá trị ``"choices"`` của stub entry (có thể rỗng).

    Returns
    -------
    bool
        True nếu là format unified (có group ``"codes"`` hoặc ``"formula"``).
    """
    return any(("codes" in e and isinstance(e.get("codes"), list)) or "formula" in e
               for e in choices_cfg)


def _extract_factors_from_choices(choices_cfg: list[dict]) -> dict[str, float]:
    """Dựng map factor ``{code_str: factor}`` từ field ``"factor"`` của từng choice.

    Đây là cách DUY NHẤT được hỗ trợ để cấu hình factor cho mean — các
    fallback cũ dạng dict cấp top-level ``"factors"`` / ``"mean_factor"`` đã bị
    bỏ (chúng là nguồn gây bug mean=0.0 âm thầm rất phổ biến: quá dễ viết 1 key
    trông hợp lý nhưng không được nhận diện, VD ``"factor"`` số ít ở top-level,
    mà không hề có lỗi nào). Được gọi khi tính mean/std/se/... cho câu SA và
    sub-question Matrix_SA trong :func:`compute_table`; nếu trả về dict rỗng thì
    caller ghi warning và cho stat đó = 0.0.

    Parameters
    ----------
    choices_cfg : list[dict]
        Giá trị ``"choices"`` của stub entry; chỉ các entry có cả ``"code"`` lẫn
        ``"factor"`` được dùng (VD ``{"code": 1, "factor": 5}``).

    Returns
    -------
    dict[str, float]
        Map code (chuỗi) → factor (float). Dict rỗng khi không choice nào có
        key ``"factor"``.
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
    """Sinh các dòng percent cho 1 câu theo cấu hình ``choices`` dạng unified.

    Được mọi nhánh ``"percent"`` của :func:`compute_table` /
    :func:`_compute_row_group` gọi khi :func:`_is_unified_choices` trả về True.
    Việc tính count/%/sig cụ thể do 2 callback của caller đảm nhận, hàm này chỉ
    quyết định thứ tự và dòng nào được hiển thị.

    Quy tắc:

    1. TẤT CẢ code riêng lẻ trong ``sorted_codes`` được hiện trước, theo thứ tự
       đã sort — TRỪ những code được đánh dấu ``"hidden": true`` qua 1 entry
       ``"code"``.
    2. Các group entry (``"codes"`` số nhiều) xuất hiện sau toàn bộ code riêng
       lẻ, theo đúng thứ tự liệt kê trong ``choices_cfg``. Group bị bỏ qua nếu
       có ``"hidden": true`` hoặc không còn code nào nằm trong ``avail_codes``.

       - ``"type": "netted"`` → dòng tổng hợp group + các sub-code (dòng % riêng)
         ngay bên dưới.
       - Mọi type khác (mặc định ``"combine"``) → chỉ dòng tổng hợp group.
    3. Entry ``"code"`` (số ít) chỉ mang metadata (``factor``, ``hidden``);
       chúng KHÔNG thay đổi vị trí hiển thị của code riêng lẻ.
    4. Entry ``"formula"`` (VD ``"[T2B] - [B2B]"``) giữ đúng vị trí của nó trong
       ``choices_cfg`` (xen giữa các group), được tính sau cùng bằng
       :func:`_formula_row`; có thể tham chiếu bất kỳ dòng code/group nào của
       block và các dòng formula đứng trước nó, bất kể vị trí liệt kê.

    Parameters
    ----------
    choices_cfg : list[dict]
        Mảng ``"choices"`` của stub entry.
    sorted_codes : list[str]
        Toàn bộ code (chuỗi) theo thứ tự hiển thị mặc định (SA/MA: sort tăng
        theo số; NUM: giá trị giảm dần).
    avail_codes : set[str]
        Tập code thực sự tồn tại (VD key của ``choices_i18n``); code trong group
        không có ở đây bị loại khỏi group.
    pct_row_fn : Callable[[str], StubRow]
        Callback dựng dòng percent cho 1 code.
    grp_row_fn : Callable[[list[str], str], StubRow]
        Callback dựng dòng group từ (danh sách code, label).

    Returns
    -------
    list[StubRow]
        Các dòng percent / group / calc theo thứ tự hiển thị.

    Raises
    ------
    ValueError
        Từ :func:`_formula_row` khi formula tham chiếu dòng không tồn tại hoặc
        biểu thức không hợp lệ.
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


def _insert_other_rows(pct_rows: list, oth: dict, sub_dfs: list, bases, n: int,
                       grp_codes: dict) -> list:
    """Chèn dòng verbatim "Khác (ghi rõ)" dưới dòng code Other / dòng group gộp.

    *oth* = ``{key: (các cột code verbatim, merged, choices, tập code)}`` từ
    pre-pass ``other_ft`` của :func:`compute_table`. Key 1 code → chèn dưới
    mỗi dòng percent của code đó; key nhiều code → dưới dòng group có đúng tập
    code đó (*grp_codes*: ``id(row) → tập code`` của các dòng group).
    Đếm respondent (1 lần / verbatim dù ghi ở nhiều cột); % trên base câu gốc;
    không sig; ``code`` None (chart/appendix bỏ qua). Nhãn ``"- <verbatim>"``,
    group ``"- <label>"``, verbatim con của group netted ``"-- <verbatim>"``.
    """
    by_set = {v[3]: k for k, v in oth.items() if len(v[3]) > 1}
    cache: dict[str, list] = {}

    def _rows_for(key: str) -> list:
        if key in cache:
            return cache[key]
        cols, merged, cfg, _ = oth[key]
        labels = {str(e["code"]): e["text"] for e in merged}

        def _mk(codes: list, label: str) -> StubRow:
            targets = [float(c) for c in codes]
            cnts = {i: _wsum(sub_dfs[i], sub_dfs[i][cols].isin(targets).any(axis=1)) for i in range(n)}
            pcts = {i: cnts[i] / bases[i] if bases[i] else 0.0 for i in range(n)}
            return StubRow(label=label, row_type="percent", counts=cnts, values=pcts)

        out: list = []
        for item in ft_render_plan(cfg, merged):
            if item[0] == "code":
                out.append(_mk([item[1]], "- " + labels[item[1]]))
                continue
            _, g_label, g_codes, g_type = item
            out.append(_mk(g_codes, "- " + g_label))
            if g_type == "netted":
                for c in g_codes:
                    out.append(_mk([c], "-- " + labels[c]))
        cache[key] = out
        return out

    result: list = []
    for r in pct_rows:
        result.append(r)
        if r.row_type == "percent" and r.code is not None and str(r.code) in oth:
            result.extend(_rows_for(str(r.code)))
        elif r.row_type == "group" and grp_codes.get(id(r)) in by_set:
            result.extend(_rows_for(by_set[grp_codes[id(r)]]))
    return result


def _resolve_display_codes(all_codes: list[str], sc_choices: list[dict]) -> list[str]:
    """Trả về danh sách code theo thứ tự hiển thị, đã loại các code bị ẩn.

    Dùng ở đường legacy (``choices`` không phải unified) của các nhánh
    ``"percent"`` trong :func:`compute_table` / :func:`_compute_row_group`.

    Code được liệt kê trong *sc_choices* được đặt lên đầu (theo thứ tự liệt kê);
    code không được nhắc tới được nối vào cuối theo thứ tự mặc định ban đầu.
    Code bị ẩn (``"hidden": true``) bị loại hẳn khỏi kết quả. Entry có code
    không nằm trong *all_codes* bị bỏ qua.

    Parameters
    ----------
    all_codes : list[str]
        Toàn bộ code (chuỗi) có sẵn, đã sort theo thứ tự hiển thị mặc định.
    sc_choices : list[dict]
        List tuỳ chọn dạng ``{"code": int | str, "hidden"?: bool}`` lấy từ key
        ``"choices"`` của stub config. Rỗng / không có → trả về *all_codes*
        nguyên vẹn (sort mặc định, hiện tất cả).

    Returns
    -------
    list[str]
        Danh sách code cần hiển thị, đúng thứ tự.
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
    """Chia giá trị thô của 1 câu NUM thành ``n_quantiles`` bin có số respondent
    xấp xỉ bằng nhau.

    Khác với bin đều độ rộng (equal-width) — vốn có thể để trống phần lớn bin
    với data lệch như thu nhập/chi tiêu (xem mode ``--width`` của
    group_numeric.py cho trường hợp đó). Được :func:`compute_table` gọi khi stub
    entry NUM có ``"num_quantile"`` và không có ``choices`` unified (choices thủ
    công luôn thắng).

    Điểm cắt lấy từ toàn bộ ``values`` (phân bố tổng/overall của câu hỏi) để mọi
    cột banner được đếm theo CÙNG ranh giới bin — giống cách code group
    T2B/B2B/NPS được cố định 1 lần từ định nghĩa thang đo, không tính lại theo
    từng cột banner. Dùng ``pd.qcut(..., duplicates="drop")`` nên số bin thực tế
    có thể ít hơn ``n_quantiles`` khi nhiều giá trị trùng.

    Parameters
    ----------
    values : pd.Series
        Giá trị số (đã ``to_numeric`` + ``dropna``) của câu NUM trên toàn bộ
        respondent của table.
    n_quantiles : int
        Số bin mong muốn; < 2 hoặc ``values`` rỗng → trả về list rỗng.

    Returns
    -------
    list[tuple[list[str], str]]
        ``[(member_value_strings, label), ...]`` — mỗi bin không rỗng 1 entry.
        Label dùng min/max thật của các giá trị nằm trong bin (không dùng mép
        interval của pandas vì có thể dính nhiễu float), dạng ``"lo-hi"``; bin
        lớn nhất (cuối) hiện dạng ``"X+"`` (khớp label equal-width của
        group_numeric.py). Giá trị nguyên được ghi dạng ``"25"`` (không ``.0``).
        List rỗng nếu ``qcut`` báo ``ValueError``.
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
    """Chuẩn hoá 1 count để ghi ra JSON: int cho count thật, float 2 chữ số thập
    phân cho count có trọng số.

    Dùng trong :meth:`StubRow.to_dict`.

    Parameters
    ----------
    v : int | float
        Giá trị count (số người hoặc tổng trọng số).

    Returns
    -------
    int | float
        ``int`` nếu ``v`` là số nguyên, ngược lại ``round(v, 2)``.
    """
    v = float(v)
    return int(v) if v.is_integer() else round(v, 2)


@dataclass
class StubRow:
    """1 dòng trong block bảng chéo (base, %, group, formula, NPS, mean, ...).

    Được các hàm tính trong module này tạo ra; ``values``/``counts``/``sig_marks``
    được key theo INDEX cột banner (int) vì ký tự cột (A, B, C...) reset lại ở
    mỗi nhóm banner nên không duy nhất.

    Attributes
    ----------
    label : str
        Nhãn hiển thị của dòng (VD nhãn choice, ``"Base"``, ``"T2B"``, ``"Mean"``).
    row_type : str
        Loại dòng: ``"base"``, ``"base_weighted"``, ``"percent"``, ``"group"``,
        ``"calc"`` (formula), ``"nps"``, hoặc tên stat (``"mean"``, ``"std"``,
        ``"se"``, ``"min"``, ``"q1"``, ``"median"``, ``"q3"``, ``"max"``).
    counts : dict[int, int]
        Index cột → count thô (tổng trọng số nếu table có weight; 0 cho dòng stat).
    values : dict[int, float]
        Index cột → tỉ lệ (0–1) hoặc giá trị stat.
    sig_marks : dict[int, str], mặc định ``{}``
        Index cột → ký tự sig (VD ``"BC"`` / ``"a"``).
    code : str | None, mặc định None
        Code choice cho dòng percent; None cho dòng stat/group.
    """
    label: str
    row_type: str
    counts: dict[int, int]          # col_index → raw count
    values: dict[int, float]        # col_index → proportion or stat value
    sig_marks: dict[int, str] = field(default_factory=dict)  # col_index → "BC" / "a"
    code: str | None = None         # numeric code for percent rows; None for stat rows

    def to_dict(self) -> dict:
        """Chuyển dòng sang dict để ghi ``chart_data.json``.

        ``values``/``counts``/``sig_marks`` được xuất thành mảng có thứ tự
        (index 0..N-1, N = index cột lớn nhất trong ``values`` + 1) thay vì
        dict; cột thiếu được điền 0.0 / 0 / ``""``. ``values`` làm tròn 4 chữ số,
        ``counts`` chuẩn hoá qua :func:`_count_out`. Key ``"sig_marks"`` chỉ có
        khi ít nhất 1 cột có ký tự sig.

        Returns
        -------
        dict
            ``{"label", "row_type", "code", "values", "counts"[, "sig_marks"]}``.
        """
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
    """Block của 1 câu hỏi (hoặc 1 row matrix / 1 vị trí rank) trong bảng.

    Đơn vị output chính của :func:`compute_table`; cũng được lồng bên trong
    :class:`RowGroupBlock` và :class:`RankingBlock`.

    Attributes
    ----------
    question_code : str
        Mã câu viết hoa (VD ``"Q5"``, ``"Q17_R3"`` cho row matrix, ``"RANK1"``
        cho vị trí rank, ``"_custom__"`` cho custom_ref).
    question_label : str
        Nhãn câu hỏi (``label`` của stub hoặc ``question_i18n`` theo ``lang``).
    answer_type : str
        Answer type gốc (``"SA"``, ``"MA"``, ``"Matrix_SA"``, ``"ranking"``,
        ``"Custom"``...).
    rows : list[StubRow]
        Các dòng của block theo thứ tự hiển thị.
    """
    question_code: str
    question_label: str
    answer_type: str
    rows: list[StubRow]

    def to_dict(self) -> dict:
        """Chuyển block sang dict (``"type": "stub"``) để ghi ``chart_data.json``.

        Returns
        -------
        dict
            ``{"type", "question", "label", "answer_type", "rows"}``, trong đó
            ``rows`` là list ``StubRow.to_dict()``.
        """
        return {
            "type":        "stub",
            "question":    self.question_code,
            "label":       self.question_label,
            "answer_type": self.answer_type,
            "rows":        [r.to_dict() for r in self.rows],
        }


@dataclass
class RowGroupBlock:
    """1 section được nhóm theo row matrix (VD theo brand), mỗi section chứa
    1 sub-block cho từng câu hỏi.

    Sinh ra bởi :func:`_compute_row_group` cho stub entry ``row_group: true``.

    Attributes
    ----------
    row_label : str
        Nhãn row dùng chung (VD tên brand).
    row_code : str
        Code row (key trong ``choices_i18n.rows``).
    sub_blocks : list[StubBlock]
        1 block cho mỗi câu trong ``items`` của row_group (bỏ câu không có dữ liệu).
    """
    row_label: str              # e.g. "1. Brand A"
    row_code:  str              # e.g. "1"
    sub_blocks: list[StubBlock]

    def to_dict(self) -> dict:
        """Chuyển section sang dict (``"type": "row_group"``) cho ``chart_data.json``.

        Returns
        -------
        dict
            ``{"type", "row_label", "row_code", "sub_blocks"}``.
        """
        return {
            "type":       "row_group",
            "row_label":  self.row_label,
            "row_code":   self.row_code,
            "sub_blocks": [b.to_dict() for b in self.sub_blocks],
        }


@dataclass
class RankingBlock:
    """Câu ranking — 1 section cho mỗi câu, sub_blocks theo từng vị trí rank
    hoặc 1 block phẳng.

    Sinh ra trong nhánh ranking của :func:`compute_table`, theo
    ``ranking_mode`` của stub entry:

    - mode = ``"rank_dist"`` → sub_blocks[0] = Rank 1, sub_blocks[1] = Rank 2, …
      (giới hạn bởi ``ranking_top_n``).
    - mode = ``"any_rank"`` → sub_blocks[0] = block phẳng kiểu MA (choice được
      xếp hạng ở bất kỳ vị trí nào).

    Attributes
    ----------
    question_code : str
        Mã câu viết hoa.
    question_label : str
        Nhãn câu hỏi.
    answer_type : str
        Luôn là ``"ranking"``.
    mode : str
        ``"rank_dist"`` hoặc ``"any_rank"``.
    sub_blocks : list[StubBlock]
        Các block con như mô tả ở trên.
    """
    question_code:  str
    question_label: str
    answer_type:    str               # always "ranking"
    mode:           str               # "rank_dist" | "any_rank"
    sub_blocks:     list[StubBlock]

    def to_dict(self) -> dict:
        """Chuyển câu ranking sang dict (``"type": "ranking"``) cho ``chart_data.json``.

        Returns
        -------
        dict
            ``{"type", "question", "label", "answer_type", "mode", "sub_blocks"}``.
        """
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
    """Lấy trọng số các dòng của *sub*, hoặc None nếu table không có trọng số.

    Mọi helper đếm/thống kê gọi hàm này để quyết định đếm dòng hay cộng trọng
    số. Trả về None khi df không có cột ``WEIGHT_COL`` hoặc đang ở trong khối
    :func:`_unweighted` (dùng cho dòng "Unweighted base").

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent (thường là lát cắt theo 1 cột banner).

    Returns
    -------
    pd.Series | None
        Cột ``WEIGHT_COL`` của *sub*, hoặc None.
    """
    if _FORCE_UNWEIGHTED.get() or WEIGHT_COL not in sub.columns:
        return None
    return sub[WEIGHT_COL]


def _is_weighted(df: pd.DataFrame) -> bool:
    """Kiểm tra table có trọng số không (df có cột ``WEIGHT_COL``).

    Khác :func:`_weights`: không bị ảnh hưởng bởi :func:`_unweighted`. Dùng
    trong :func:`_bases` / :func:`_base_rows` để quyết định có sinh 2 dòng base.

    Parameters
    ----------
    df : pd.DataFrame
        Data respondent của table.

    Returns
    -------
    bool
        True nếu có cột ``WEIGHT_COL``.
    """
    return WEIGHT_COL in df.columns


@contextlib.contextmanager
def _unweighted():
    """Context manager tạm tắt trọng số trong khối ``with``.

    Set context var ``_FORCE_UNWEIGHTED`` = True để :func:`_weights` trả về
    None, nên mọi helper đếm trả về số respondent thật; reset lại khi thoát
    khối. Dùng trong :func:`_bases` để tính dòng "Unweighted base".

    Yields
    ------
    None
    """
    tok = _FORCE_UNWEIGHTED.set(True)
    try:
        yield
    finally:
        _FORCE_UNWEIGHTED.reset(tok)


def _wsum(sub: pd.DataFrame, cond: pd.Series) -> "int | float":
    """Đếm số dòng có *cond* = True — hoặc tổng trọng số của chúng khi có weight.

    Helper đếm nền tảng cho mọi count/base trong module. NaN trong *cond* được
    coi là False.

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent (dùng để lấy trọng số qua :func:`_weights`).
    cond : pd.Series
        Mask boolean, index khớp với *sub*.

    Returns
    -------
    int | float
        ``int`` (số dòng) khi không có weight; ``float`` (tổng trọng số) khi có.
        0 nếu *cond* rỗng.
    """
    if len(cond) == 0:
        return 0
    cond = cond.fillna(False).astype(bool)
    w = _weights(sub)
    if w is None:
        return int(cond.sum())
    return float(w[cond].sum())


def _wdesc(x: pd.Series, sub: pd.DataFrame) -> "tuple[float, float, float]":
    """Tính (mean, std, standard error) của các giá trị số *x*.

    Index của *x* khớp với *sub*; NaN bị bỏ. Có trọng số: mean = Σwx/Σw,
    std = √(Σw(x-m)²/Σw · n/(n-1)), SE theo Taylor linearization
    √(n/(n-1) · Σw²(x-m)²) / Σw — tất cả quy về công thức mẫu thông thường khi
    mọi trọng số = 1. Được :func:`_desc_stat` gọi cho mean/std/se.

    Parameters
    ----------
    x : pd.Series
        Giá trị (sẽ được ``to_numeric`` + ``dropna``).
    sub : pd.DataFrame
        Tập respondent chứa *x* (để lấy trọng số).

    Returns
    -------
    tuple[float, float, float]
        (mean, std, se). ``(0, 0, 0)`` khi không có giá trị hoặc tổng trọng số
        ≤ 0; std/se = 0 khi chỉ có 1 giá trị.
    """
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
    """Tính quantile của *x* (index khớp với *sub*; NaN bị bỏ).

    Không trọng số: nội suy tuyến tính giữa các order statistic (mặc định của
    numpy/pandas, = Excel QUARTILE.INC). Có trọng số: trọng số được scale lại
    để tổng = n (nên kết quả không phụ thuộc thang trọng số), mỗi giá trị
    chiếm 1 đoạn dài w_k trên trục "mở rộng" đã sort, rồi áp cùng quy tắc tại vị
    trí h = q·(n-1): lấy x tại floor(h) và ceil(h), nội suy tuyến tính. Khi mọi
    trọng số bằng nhau thì đúng bằng quy tắc không trọng số. Respondent có
    trọng số 0 bị bỏ qua. Được :func:`_desc_stat` gọi cho q1/median/q3.

    Parameters
    ----------
    x : pd.Series
        Giá trị số.
    sub : pd.DataFrame
        Tập respondent chứa *x* (để lấy trọng số).
    q : float
        Mức quantile trong [0, 1] (VD 0.25, 0.5, 0.75).

    Returns
    -------
    float
        Giá trị quantile; 0.0 khi không có giá trị (hoặc mọi trọng số = 0).
    """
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
        """Trả về giá trị tại vị trí *t* (0-based) trên trục mở rộng theo trọng số."""
        k = int(np.searchsorted(cum, t, side="right"))
        return float(v[min(k, n - 1)])

    h = q * (n - 1)
    lo = np.floor(h)
    x_lo, x_hi = _at(lo), _at(np.ceil(h))
    return x_lo + (h - lo) * (x_hi - x_lo)


def _desc_stat(stat: str, x: pd.Series, sub: pd.DataFrame) -> float:
    """Tính 1 thống kê mô tả của *x*, làm tròn 2 chữ số thập phân.

    Có trọng số khi *sub* mang trọng số (min/max luôn là giá trị thật). Được
    dùng cho mọi dòng stat (``DESC_STATS``) của SA/NUM/MA/Matrix/multiplenumber.

    Parameters
    ----------
    stat : str
        Một trong ``"mean"``, ``"std"``, ``"se"``, ``"min"``, ``"max"``,
        ``"median"``, ``"q1"``, ``"q3"``.
    x : pd.Series
        Giá trị (sẽ được ``to_numeric`` + ``dropna``).
    sub : pd.DataFrame
        Tập respondent chứa *x* (để lấy trọng số).

    Returns
    -------
    float
        Giá trị stat; 0.0 khi không có giá trị nào.
    """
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
    """Tính an toàn 1 biểu thức số học: chỉ cho phép số, +, -, *, / và ngoặc
    (không tên biến, không gọi hàm, không attribute). Chia cho 0 → 0.

    Dùng bởi :func:`_formula_row` sau khi đã thay các tham chiếu ``[x]`` bằng số.

    Parameters
    ----------
    expr : str
        Biểu thức, VD ``"(0.45) - (0.12)"``.

    Returns
    -------
    float
        Kết quả.

    Raises
    ------
    ValueError
        Khi biểu thức chứa thành phần ngoài số / + - * / / dấu +- đơn / ngoặc.
    SyntaxError
        Khi biểu thức không parse được.
    """
    import ast
    import operator as op
    ops = {ast.Add: op.add, ast.Sub: op.sub, ast.Mult: op.mul, ast.Div: op.truediv}

    def ev(node):
        """Đệ quy tính giá trị 1 node AST; raise ValueError với node không được phép."""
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
    """Dựng 1 dòng tính từ các dòng khác của cùng block (dòng formula, row_type
    ``"calc"``).

    VD ``{"label": "T2B - B2B", "formula": "[T2B] - [B2B]"}``. ``[x]`` tham chiếu
    1 dòng theo label (khớp đầu tiên), nếu không có thì theo code choice; formula
    được áp dụng theo từng cột banner lên tỉ lệ (``values``) và, riêng biệt, lên
    ``counts``. Dòng formula không có sig. Được gọi từ
    :func:`_render_unified_choices_rows`.

    Parameters
    ----------
    entry : dict
        Entry trong ``choices``: ``"formula"`` (bắt buộc), ``"label"`` (tuỳ
        chọn, mặc định = chuỗi formula).
    by_label : dict
        Map label → ``StubRow`` của các dòng đã có trong block.
    by_code : dict
        Map code (chuỗi) → ``StubRow`` của các dòng percent đã có.

    Returns
    -------
    StubRow
        Dòng ``row_type="calc"``. Tập cột = hợp các index cột của các dòng
        được tham chiếu (hoặc ``[0]`` nếu không có).

    Raises
    ------
    ValueError
        Khi 1 tham chiếu không khớp label/code nào trong block, hoặc biểu thức
        không hợp lệ.
    """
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
        """Tính formula tại cột *i* trên thuộc tính *attr* (``"values"`` hoặc ``"counts"``)."""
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
    """Dict ``{banner_idx: base}`` (có trọng số khi table có weight) kèm thuộc
    tính ``.unweighted`` — số respondent thật cho dòng "Unweighted base".

    Tạo bởi :func:`_bases`, tiêu thụ bởi :func:`_base_rows` và mọi phép chia %.
    """
    unweighted: dict


def _bases(fn, idxs, df: pd.DataFrame) -> _Bases:
    """Tính base cho từng cột banner, cả bản có trọng số lẫn không trọng số.

    Gọi ``fn(i)`` cho mỗi index; nếu table có trọng số thì gọi lại trong khối
    :func:`_unweighted` để lấy số người thật, ngược lại ``.unweighted`` = bản
    sao của chính base. Mọi nhánh câu hỏi trong :func:`compute_table` dùng hàm
    này để dựng base.

    Parameters
    ----------
    fn : Callable[[int], int | float]
        Hàm tính base cho 1 index cột banner.
    idxs : Iterable[int]
        Các index cột banner (thường ``range(len(banner_cols))``).
    df : pd.DataFrame
        Data respondent của table (để biết có trọng số không).

    Returns
    -------
    _Bases
        Dict ``{idx: base}`` kèm ``.unweighted``.
    """
    b = _Bases({i: fn(i) for i in idxs})
    if _is_weighted(df):
        with _unweighted():
            b.unweighted = {i: fn(i) for i in idxs}
    else:
        b.unweighted = dict(b)
    return b


def _base_rows(bases: dict, df: pd.DataFrame) -> "list[StubRow]":
    """Sinh dòng base cho 1 block.

    Table không trọng số: 1 dòng "Base". Table có trọng số: "Unweighted base"
    (row_type ``"base"`` — số respondent thật, cũng là N mà chart_data/appendix
    hiển thị) + "Weighted base" (row_type ``"base_weighted"``). Nếu *bases*
    không có thuộc tính ``.unweighted`` thì luôn trả 1 dòng "Base".

    Parameters
    ----------
    bases : dict
        Base theo index cột, thường là ``_Bases`` từ :func:`_bases`.
    df : pd.DataFrame
        Data respondent của table (để biết có trọng số không).

    Returns
    -------
    list[StubRow]
        1 hoặc 2 dòng base.
    """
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
    """Trả về mảng float 0/1: 1 nếu respondent chọn *code*, ngược lại 0.

    Mọi caller giờ đều truyền cột số riêng lẻ (SA, hoặc cột binary MA/ranking)
    nên luôn so sánh bằng số. Tham số *atype* được giữ để tương thích signature
    nhưng không còn dùng để phân nhánh. (Ghi chú: hiện không còn chỗ nào trong
    package gọi hàm này — sig test đã chuyển sang ``sig_test`` samplers.)

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    col : str
        Tên cột trong *sub*.
    code : str
        Code cần so (được ép ``int``); giá trị không phải số / NaN tính là -1.
    atype : str
        Answer type — không dùng.

    Returns
    -------
    np.ndarray
        Mảng float 0.0/1.0, độ dài = số dòng của *sub*.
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
    """Tính ký tự sig cho 1 code của 1 cột (cột binary MA, cột vị trí ranking, ...).

    Wrapper mỏng quanh :func:`_compute_sig_for_col` / ``sig_test.run_sig``; xem
    module ``sig_test`` để biết các option (levels, min_base, sig_pairs,
    p_adjust, sig_total). Base = respondent đã trả lời *col* trong từng cột
    banner. Với MA, caller truyền cột binary và ``code="1"``.

    Parameters
    ----------
    col : str
        Cột data cần test.
    code : str
        Code (giá trị) được coi là "chọn".
    atype : str
        Answer type — không ảnh hưởng tính toán (giữ cho tương thích).
    df : pd.DataFrame
        Data respondent của table (toàn bộ, không lát cắt).
    banner_cols : list[BannerColumn]
        Các cột banner (mask + ký tự sig).
    sig_config : dict
        Cấu hình sig của table (đọc qua ``SigOptions.from_config``; ``enabled``
        False → không có ký tự).

    Returns
    -------
    dict[int, str]
        Index cột banner → ký tự sig (chuỗi rỗng nếu không có).
    """
    return _compute_sig_for_col(col, [code], df, banner_cols, sig_config)[code]


def _compute_sig_for_col(
    col: str,
    codes: list[str],
    df: pd.DataFrame,
    banner_cols: list[BannerColumn],
    sig_config: dict,
) -> dict[str, dict[int, str]]:
    """Tính ký tự sig cho mọi code của 1 câu 1-cột (SA, sub-question Matrix_SA,
    cột binary MA) trong 1 lượt vector hoá.

    Dùng ở các nhánh ``"percent"`` của SA / Matrix_SA / sub-question ref /
    row_group để tính sig cho tất cả code cùng lúc.

    Parameters
    ----------
    col : str
        Cột data của câu hỏi.
    codes : list[str]
        Các code cần test (mỗi code là 1 chỉ báo "giá trị == code").
    df : pd.DataFrame
        Data respondent của table.
    banner_cols : list[BannerColumn]
        Các cột banner.
    sig_config : dict
        Cấu hình sig của table.

    Returns
    -------
    dict[str, dict[int, str]]
        ``{code_str: {banner_idx: mark_str}}``. Khi sig tắt, *codes* rỗng hoặc
        *col* không có trong df → mọi ký tự là ``""``.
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
    """Tính ký tự sig cho 1 dòng group (T2B/B2B/net) của câu SA 1-cột.

    Chỉ báo: 1 = câu trả lời thuộc bất kỳ code nào trong *group_codes*.

    Parameters
    ----------
    col : str
        Cột data của câu SA.
    group_codes : list[str]
        Các code trong group.
    df : pd.DataFrame
        Data respondent của table.
    banner_cols : list[BannerColumn]
        Các cột banner.
    sig_config : dict
        Cấu hình sig của table.

    Returns
    -------
    dict[int, str]
        Index cột → ký tự sig; ``{}`` khi sig tắt, group rỗng hoặc thiếu cột.
    """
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
    """Tính ký tự sig cho 1 dòng net/combine của câu MA dạng binary.

    Chỉ báo: 1 = respondent chọn ít nhất 1 code trong *group_codes*; base =
    respondent có ít nhất 1 cột binary khác NaN (giống :func:`_base_count_ma`).

    Parameters
    ----------
    rawdata_cols : list
        Toàn bộ cột binary của câu MA (``rawdata_columns`` trong metadata).
    group_codes : list[str]
        Các code trong group (map sang cột qua ``_ma_col_map``).
    df : pd.DataFrame
        Data respondent của table.
    banner_cols : list[BannerColumn]
        Các cột banner.
    sig_config : dict
        Cấu hình sig của table.

    Returns
    -------
    dict[int, str]
        Index cột → ký tự sig; ``{}`` khi sig tắt hoặc không map được cột nào.
    """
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
    """Tính ký tự sig cho dòng mean (t-test trên điểm từng respondent).

    Dùng cho dòng Mean của câu SA (có factor) và NUM trong :func:`compute_table`.

    Parameters
    ----------
    values : pd.Series
        Điểm của từng respondent, index khớp df (code đã map qua factor với SA,
        giá trị thô với NUM); NaN = không trả lời.
    banner_cols : list[BannerColumn]
        Các cột banner.
    sig_config : dict
        Cấu hình sig của table.
    df : pd.DataFrame | None, mặc định None
        Data respondent, chỉ dùng để lấy trọng số; None → không trọng số.

    Returns
    -------
    dict[int, str]
        Index cột → ký tự sig; ``{}`` khi sig tắt.
    """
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
    """Sig test cho câu matrix ở paired mode (``banner_matrix`` /
    ``matrix_orientation: "horizontal"``).

    Mỗi cột banner đọc 1 cột data *khác nhau* (mỗi brand 1 cột), nên
    ``method: "related"`` chạy paired t-test trên những respondent trả lời cả 2
    cột brand; các method khác chạy test độc lập. Chỉ test các cột có đúng 1
    ``matrix_row_code``; cột gộp ``matrix_row_codes`` và cột Total bị bỏ qua
    (không đủ điều kiện so sánh).

    Parameters
    ----------
    codes : list[str]
        Các code choice cần test.
    banner_cols : list[BannerColumn]
        Các cột banner (mang ``matrix_row_code`` / ``matrix_row_codes``).
    df : pd.DataFrame
        Data respondent của table.
    col_fn : Callable[[BannerColumn], str | pd.DataFrame | None]
        Trả về nguồn data cho 1 cột banner: tên cột (SA — so với từng code),
        hoặc DataFrame 0/1 có 1 cột cho mỗi code trong *codes* (Matrix_MA — NaN
        = không trả lời row đó); None → bỏ qua cột banner đó.
    sig_config : dict
        Cấu hình sig của table (``method``, ``levels``...).

    Returns
    -------
    dict[str, dict[int, str]]
        ``{code: {banner_idx: mark}}``; toàn ``""`` khi sig tắt hoặc *codes* rỗng.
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
        src = col_fn(bc)
        if isinstance(src, pd.DataFrame):          # Matrix_MA: 0/1 frame, 1 column / code
            samplers[i] = frame_sampler(src[list(codes)], _weights(df))
            continue
        if src is None or src not in df.columns:
            continue
        samplers[i] = indicator_sampler(df[src], targets, _weights(df))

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
    """Xác định cột DataFrame thật của 1 sub-question matrix.

    Lấy từ ``rawdata_columns[0]``; nếu không có thì fallback sang ``label``.

    Parameters
    ----------
    sub_meta : dict
        Entry sub-question trong ``sub_questions`` của metadata.
    fallback : str, mặc định ""
        Giá trị trả về nếu thiếu cả ``rawdata_columns`` lẫn ``label``.

    Returns
    -------
    str
        Tên cột.
    """
    rc = sub_meta.get("rawdata_columns", [])
    return rc[0] if rc else sub_meta.get("label", fallback)


def _build_row_col_map(q_meta: dict) -> dict[str, str]:
    """Dựng map ``row_index`` (str) → cột df thật, từ ``sub_questions.rawdata_columns``.

    Dùng ở paired mode của :func:`compute_table` để tìm cột cho từng brand row
    (fallback ``label`` của sub-question nếu thiếu ``rawdata_columns``).

    Parameters
    ----------
    q_meta : dict
        Entry metadata của câu matrix (có ``sub_questions``).

    Returns
    -------
    dict[str, str]
        ``{row_index: column_name}``; sub-question không có ``row_index`` bị bỏ.
    """
    result: dict[str, str] = {}
    for sm in q_meta.get("sub_questions", {}).values():
        ri = str(sm.get("row_index", ""))
        if ri:
            rc = sm.get("rawdata_columns", [])
            result[ri] = rc[0] if rc else sm.get("label", "")
    return result


def _base_count_ma(sub: pd.DataFrame, rawdata_cols: list) -> "int | float":
    """Base cho MA dạng binary: số dòng có ít nhất 1 cột binary khác NaN.

    Cũng dùng làm base cho ``multiplenumber`` (mỗi category 1 cột số).

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent (lát cắt 1 cột banner).
    rawdata_cols : list
        Các cột binary của câu (cột không có trong *sub* bị bỏ qua).

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số); 0 nếu không có cột nào.
    """
    cols = [c for c in rawdata_cols if c in sub.columns]
    if not cols:
        return 0
    return _wsum(sub, sub[cols].notna().any(axis=1))


def _code_count_ma(sub: pd.DataFrame, rawdata_cols: list, code: str) -> "int | float":
    """Đếm số dòng chọn *code* ở MA dạng binary (cột binary của code == 1).

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    rawdata_cols : list
        Các cột binary của câu (map code → cột qua ``_ma_col_map``).
    code : str
        Code choice.

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số); 0 nếu không tìm thấy cột.
    """
    col = _ma_col_map(rawdata_cols).get(code)
    if col is None or col not in sub.columns:
        return 0
    return _wsum(sub, pd.to_numeric(sub[col], errors="coerce") == 1)


def _code_count_ma_union(sub: pd.DataFrame, rawdata_cols: list, codes: list[str]) -> "int | float":
    """Đếm respondent chọn BẤT KỲ code nào trong *codes* ở MA dạng binary
    (dùng cho dòng net/combine và NPS của MA).

    Mỗi respondent chỉ được đếm 1 lần — cộng count từng code sẽ đếm 2 lần
    người chọn 2 code của cùng net.

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    rawdata_cols : list
        Các cột binary của câu.
    codes : list[str]
        Các code trong net.

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số); 0 nếu không map được cột nào.
    """
    cm = _ma_col_map(rawdata_cols)
    cols = [cm[c] for c in codes if c in cm and cm[c] in sub.columns]
    if not cols:
        return 0
    return _wsum(sub, (sub[cols].apply(pd.to_numeric, errors="coerce") == 1).any(axis=1))


# ── Count helpers ──────────────────────────────────────────────────────────────
# All return a respondent count, or a weight sum on weighted tables (_wsum).

def _base_count(sub: pd.DataFrame, col: str) -> "int | float":
    """Base cho câu 1-cột: số dòng có giá trị khác NaN và khác chuỗi rỗng.

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent (lát cắt 1 cột banner).
    col : str
        Cột data của câu (phải tồn tại trong *sub*).

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số).
    """
    s_ = sub[col]
    if len(s_) == 0:
        return 0
    return _wsum(sub, s_.notna() & (s_.astype(str).str.strip() != ""))


def _code_count_sc(sub: pd.DataFrame, col: str, code: str) -> "int | float":
    """Đếm số dòng có giá trị cột *col* (ép số) bằng *code* — dùng cho SA 1-cột.

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    col : str
        Cột data (phải tồn tại trong *sub*).
    code : str
        Code choice (ép ``int``).

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số).
    """
    return _wsum(sub, pd.to_numeric(sub[col], errors="coerce") == int(code))


def _code_counts_sc_batch(sub: pd.DataFrame, col: str, codes: list[str]) -> "dict[str, int | float]":
    """Đếm mọi code SA trong 1 lượt ``value_counts`` (hoặc ``groupby`` cộng
    trọng số khi có weight).

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent (lát cắt 1 cột banner).
    col : str
        Cột data của câu SA.
    codes : list[str]
        Các code cần đếm (ép ``int`` khi tra).

    Returns
    -------
    dict[str, int | float]
        ``{code: count}``; toàn 0 nếu *col* không có trong *sub*.
    """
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
    """Đếm mọi code MA (dạng binary) trong 1 phép cộng vector hoá.

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent (lát cắt 1 cột banner).
    rawdata_cols : list
        Các cột binary của câu.
    codes : list[str]
        Các code cần đếm.

    Returns
    -------
    dict[str, int | float]
        ``{code: count}`` (số dòng có cột binary == 1, hoặc tổng trọng số);
        code không map được cột → 0.
    """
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
    """Base của vị trí rank *n*: số dòng mà respondent xếp hạng tới ít nhất *n*
    vị trí (cột thứ n-1 khác NaN).

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    rank_cols : list[str]
        Cột theo vị trí rank (``rank_cols[0]`` = Rank 1, ...).
    n : int
        Vị trí rank (1-based).

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số); 0 nếu *n* ngoài phạm vi hoặc thiếu cột.
    """
    if n < 1 or n > len(rank_cols):
        return 0
    col = rank_cols[n - 1]
    if col not in sub.columns:
        return 0
    return _wsum(sub, sub[col].notna())


def _code_count_rank_at(sub: pd.DataFrame, rank_cols: list[str], code: str, position: int) -> "int | float":
    """Đếm số dòng có choice ở vị trí rank *position* (1-based) bằng *code*.

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    rank_cols : list[str]
        Cột theo vị trí rank.
    code : str
        Code choice (ép ``int``).
    position : int
        Vị trí rank (1-based).

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số); 0 nếu *position* ngoài phạm vi hoặc thiếu cột.
    """
    if position < 1 or position > len(rank_cols):
        return 0
    col = rank_cols[position - 1]
    if col not in sub.columns:
        return 0
    return _wsum(sub, pd.to_numeric(sub[col], errors="coerce") == int(code))


def _base_count_rank_any(sub: pd.DataFrame, rank_cols: list[str]) -> "int | float":
    """Base cho mode ``any_rank``: số dòng mà respondent xếp hạng ít nhất 1 choice
    (bất kỳ cột rank nào khác NaN).

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    rank_cols : list[str]
        Cột theo vị trí rank.

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số); 0 nếu không có cột nào.
    """
    cols = [c for c in rank_cols if c in sub.columns]
    if not cols:
        return 0
    return _wsum(sub, sub[cols].notna().any(axis=1))


def _code_count_rank_any(sub: pd.DataFrame, rank_cols: list[str], code: str) -> "int | float":
    """Đếm số dòng có *code* xuất hiện ở BẤT KỲ vị trí rank nào (mỗi người 1 lần).

    Parameters
    ----------
    sub : pd.DataFrame
        Tập respondent.
    rank_cols : list[str]
        Cột theo vị trí rank.
    code : str
        Code choice (ép ``int``).

    Returns
    -------
    int | float
        Số người (hoặc tổng trọng số); 0 nếu không có cột nào.
    """
    cols = [c for c in rank_cols if c in sub.columns]
    if not cols:
        return 0
    v = int(code)
    return _wsum(sub, (pd.concat(
        [pd.to_numeric(sub[c], errors="coerce") for c in cols], axis=1,
    ) == v).any(axis=1))


# ── Main ───────────────────────────────────────────────────────────────────────

def _i18n(d: dict, lang: str, fallback: str = "") -> str:
    """Chọn nhãn phù hợp nhất từ 1 dict i18n theo ngôn ngữ ưu tiên.

    Thứ tự ưu tiên: lang → "en" → "vi" → giá trị khác rỗng đầu tiên → fallback.

    Parameters
    ----------
    d : dict
        Dict i18n, VD ``{"vi": "...", "en": "..."}``.
    lang : str
        Ngôn ngữ ưu tiên (``"vi"`` / ``"en"``...).
    fallback : str, mặc định ""
        Giá trị trả về khi *d* rỗng hoặc mọi giá trị đều rỗng.

    Returns
    -------
    str
        Nhãn đã chọn.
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
    """Lấy nhãn hiển thị của 1 code choice theo ngôn ngữ yêu cầu.

    Parameters
    ----------
    choices_i18n : dict
        Map code → dict i18n (VD ``choices_i18n`` hoặc ``choices_i18n.columns``).
    code : str
        Code choice.
    lang : str, mặc định "vi"
        Ngôn ngữ ưu tiên (xem :func:`_i18n`).

    Returns
    -------
    str
        Nhãn; chính *code* nếu không tìm thấy entry.
    """
    entry = choices_i18n.get(str(code), {})
    if not entry:
        return str(code)
    return _i18n(entry, lang, str(code))


def _row_label_text(v: object, lang: str = "vi") -> str:
    """Chuyển nhãn row matrix (dict i18n hoặc chuỗi) thành text hiển thị.

    Parameters
    ----------
    v : object
        Giá trị trong ``choices_i18n.rows``: dict i18n hoặc giá trị bất kỳ.
    lang : str, mặc định "vi"
        Ngôn ngữ ưu tiên khi *v* là dict (xem :func:`_i18n`).

    Returns
    -------
    str
        Nhãn; ``str(v)`` nếu *v* không phải dict.
    """
    if isinstance(v, dict):
        return _i18n(v, lang)
    return str(v)


def _parse_sub_q_ref(q: str, q_pos_to_meta: dict) -> dict | None:
    """Parse cú pháp ``'Q14_r10'`` → trả về dict meta của sub-question, hoặc None
    nếu không phải sub-ref.

    Rule 3: khi 1 sub-question matrix được tham chiếu trực tiếp (VD Q14_r10),
    nó hoạt động như 1 câu SA/MA thường, dùng ``columns`` của câu cha làm
    choices. Trả về None nếu chuỗi không khớp pattern ``{label}_r{n}``, câu cha
    không có trong metadata / không phải matrix, hoặc không có sub-question nào
    có ``row_index == n``.

    Parameters
    ----------
    q : str
        Giá trị ``"question"`` của stub entry.
    q_pos_to_meta : dict
        Map label câu → entry metadata.

    Returns
    -------
    dict | None
        Entry sub-question tìm được, hoặc None.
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
    """Kiểm tra rule 1 & 2 của row_group; trả về dict rows dùng chung nếu hợp lệ.

    Rule 1: mọi item phải là câu matrix (Matrix_SA / Matrix_MA / Matrix_NUM).
    Rule 2: mọi item phải có ``choices_i18n.rows`` giống hệt nhau (và không rỗng).
    Được :func:`_compute_row_group` gọi đầu tiên.

    Parameters
    ----------
    items : list[dict]
        Mảng ``"items"`` của stub entry row_group.
    q_pos_to_meta : dict
        Map label câu → entry metadata.

    Returns
    -------
    dict
        ``choices_i18n.rows`` dùng chung (của item đầu tiên).

    Raises
    ------
    ValueError
        Khi ``items`` rỗng, 1 câu không có trong metadata, không phải matrix,
        không có ``choices_i18n.rows``, hoặc rows khác với item đầu tiên.
    """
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
    """Tính các block cho 1 stub entry ``row_group: true``.

    Được :func:`compute_table` gọi khi gặp entry ``row_group``. Với mỗi row dùng
    chung (VD mỗi brand), tính cho từng câu trong ``items`` 1 block con gồm base
    và percent (hỗ trợ ``choices`` unified / legacy ``groups`` + ``choices``,
    ``label``, ``stats`` riêng cho từng item). Chỉ các stat ``"base"`` và
    ``"percent"`` được xử lý ở đây — các stat khác (mean, nps...) trong
    ``stats`` của item bị bỏ qua. Câu có row không tìm thấy sub-question, hoặc
    cột SA không có trong df, bị bỏ khỏi section đó.

    Parameters
    ----------
    group_cfg : dict
        Stub entry row_group: ``{"row_group": true, "items": [...]}``; mỗi item
        có ``"question"`` và tuỳ chọn ``"label"``, ``"stats"`` (mặc định
        ``["base", "percent"]``), ``"choices"``, ``"groups"``.
    banner_cols : list[BannerColumn]
        Các cột banner.
    df : pd.DataFrame
        Data respondent của table.
    sig_config : dict
        Cấu hình sig của table.
    q_pos_to_meta : dict
        Map label câu → entry metadata.
    lang : str, mặc định "vi"
        Ngôn ngữ nhãn: ``"vi"`` hoặc ``"en"``.

    Returns
    -------
    list[RowGroupBlock]
        1 ``RowGroupBlock`` cho mỗi row dùng chung có ít nhất 1 block con, mỗi
        block chứa 1 ``StubBlock`` cho từng câu.

    Raises
    ------
    ValueError
        Từ :func:`_validate_row_group` khi items vi phạm rule row_group.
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
                        """Dựng dòng % (kèm sig) cho 1 code của sub-question trong row_group."""
                        cnts_: dict[int, int]   = {i: _batch[i].get(code, 0) for i in range(nb)}
                        pcts_: dict[int, float] = {i: cnts_[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(nb)}
                        if is_sub_ma:
                            _bin = _ma_col_map(sub_raw_cols).get(code)
                            sig_ = _compute_sig_marks(_bin, "1", "SA", df, banner_cols, sig_config) if _bin else {}
                        else:
                            sig_ = _sa_sigs.get(code, {})
                        return StubRow(label=_choice_label(col_choices, code, lang), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                    def _rg_grp_row(grp_codes: list[str], label: str) -> StubRow:
                        """Dựng dòng group (net, MA đếm union) kèm sig từ *grp_codes* với nhãn *label*."""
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
    """Tính toàn bộ block bảng chéo cho 1 table item.

    Hàm public chính của module — ``TableStep`` gọi 1 lần cho mỗi table item
    trong ``datatable.json`` (sau khi đã áp filter cấp table, dựng banner và
    ``sig_config``). Duyệt ``stub_configs`` theo đúng thứ tự và, tuỳ loại entry,
    sinh block:

    - entry có ``"filter"`` → chạy lại đệ quy chính entry đó trên tập respondent
      đã lọc (mask banner thu hẹp tương ứng), nên base/%/stat/sig đều theo tập
      đã lọc; ``"filter_label"`` (nếu có) được nối vào label: ``"... (Base: X)"``.
    - ``"row_group": true`` → :func:`_compute_row_group`.
    - ``"type": "custom_ref"`` → 1 block ``"_custom__"`` với mỗi choice của
      ``custom_defs[ref]`` là 1 dòng % (base = mọi respondent của cột banner;
      không có sig).
    - ``"question"`` dạng ``Q_r{n}`` → sub-question matrix như câu SA/MA phẳng.
    - Câu matrix khi banner ở paired mode (``banner_matrix`` / horizontal) →
      1 block duy nhất, mỗi cột banner đọc cột của brand tương ứng.
    - Câu matrix thường → 1 block cho mỗi sub-question (row), hỗ trợ percent,
      NPS và DESC_STATS (Matrix_SA cần ``factor``; Matrix_MA mean = số cột chọn
      trung bình).
    - ``ranking`` → :class:`RankingBlock` theo ``ranking_mode`` (``"rank_dist"``
      mặc định, giới hạn ``ranking_top_n``; hoặc ``"any_rank"``).
    - ``FT`` → mỗi verbatim (chuẩn hoá, không phân biệt hoa/thường) 1 dòng %,
      code ổn định theo ``ft_codes``; net/combine bằng ``choices`` như SA;
      verbatim mới nối cuối (xem ``ft_codes.py``).
    - ``multiplenumber`` → % có nhập theo từng category; ``mean`` dùng base cả
      câu làm mẫu số chung (category thiếu = 0) nên tổng mean các category bằng
      tổng của câu constant-sum; std/se/min/max dùng tập giá trị đã nhập của
      riêng category.
    - SA / MA / NUM → base, percent (unified choices hoặc legacy groups; NUM
      có thể group bằng ``choices`` hoặc ``num_quantile``), NPS, DESC_STATS
      (SA bắt buộc ``factor``, thiếu → warning + dòng 0.0; MA mean = số code
      chọn trung bình), sig cho %/group/mean.

    Stat được xuất theo thứ tự cố định ``DEFAULT_STATS_ORDER`` (trừ FT, theo
    thứ tự ``stats`` của entry). Entry thiếu ``"question"``, câu không có trong
    metadata, hoặc cột không có trong df bị bỏ qua (có log với vài trường hợp).

    Parameters
    ----------
    stub_configs : list[dict]
        Mảng ``"stub"`` của table item trong ``datatable.json``.
    banner_cols : list[BannerColumn]
        Các cột banner đã dựng (mask boolean khớp index *df*, ký tự sig,
        ``is_total``, ``matrix_row_code(s)`` ở paired mode).
    df : pd.DataFrame
        Data respondent của bảng (đã lọc theo filter cấp table); có cột
        ``WEIGHT_COL`` nếu table có trọng số.
    metadata : dict
        Nội dung ``metadata.json``. Hiện không được đọc trực tiếp trong hàm,
        chỉ truyền tiếp khi gọi đệ quy cho stub ``filter``.
    sig_config : dict
        Cấu hình sig của table item (do ``TableStep`` dựng từ ``tables[]``;
        ``enabled`` False → không có ký tự sig).
    col_map : dict[str, str] | None, mặc định None
        Map tham chiếu câu (label/``q{pos}``) → tên cột thật trong df. None →
        dùng chính tham chiếu làm tên cột.
    q_pos_to_meta : dict[str, dict] | None, mặc định None
        Map tham chiếu câu (label/``q{pos}``) → entry metadata. None → mọi câu
        thường bị bỏ qua (không tìm được meta).
    tag : str, mặc định ""
        Tiền tố cho log tiến độ (VD ``"[1/3] General"``).
    custom_defs : dict[str, list] | None, mặc định None
        Định nghĩa filter-group dùng lại được từ các item ``_custom_defs``. Key là
        label group; value là list choice dict
        ``{"code": int, "label": str, "filter": {...}}``.
    lang : str, mặc định "vi"
        Ngôn ngữ hiển thị cho nhãn câu hỏi / choice: ``"vi"`` hoặc ``"en"``.
        Được truyền tới :func:`_choice_label` và :func:`_row_label_text`.

    Returns
    -------
    list[StubBlock | RowGroupBlock | RankingBlock]
        Các block theo thứ tự stub.

    Raises
    ------
    ValueError
        Khi row_group không hợp lệ (:func:`_validate_row_group`) hoặc formula
        trong ``choices`` sai (:func:`_formula_row`).
    """

    def _resolve(q: str) -> str:
        """Đổi tham chiếu câu *q* thành tên cột df qua ``col_map`` (không có thì giữ nguyên)."""
        return col_map[q] if col_map and q in col_map else q

    def _get_meta(q: str) -> dict | None:
        """Tra entry metadata của câu *q* trong ``q_pos_to_meta`` (None nếu không có)."""
        return q_pos_to_meta.get(q) if q_pos_to_meta else None

    def _clabel(choices: dict, code: str) -> str:
        """Nhãn choice theo ``lang`` của bảng (bọc :func:`_choice_label`)."""
        return _choice_label(choices, code, lang)

    def _rlabel(v: object) -> str:
        """Nhãn row matrix theo ``lang`` của bảng (bọc :func:`_row_label_text`)."""
        return _row_label_text(v, lang)

    def _qlabel_from_meta(q_meta: dict, fallback: str = "") -> str:
        """Nhãn câu hỏi theo ``lang`` từ ``question_i18n``; fallback ``label`` rồi *fallback*."""
        qi = q_meta.get("question_i18n", {})
        return _i18n(qi, lang) or q_meta.get("label", fallback) or fallback

    def _eval_filter_stub(flt: dict) -> pd.Series:
        """Đánh giá filter của 1 choice ``_custom_defs`` trên toàn bộ ``df``.

        Dùng chung ``banner_builder.eval_filter`` (cùng cú pháp với filter cấp
        table: ``question``/``codes``/``op``/``range``, lồng ``and``/``or``/``not``);
        leaf kiểu cũ có ``"negate": true`` được đổi thành ``{"not": leaf}``.
        """
        from surveyflow.steps.table.banner_builder import eval_filter

        def _conv(f):
            """Đổi leaf ``negate`` (cú pháp cũ) sang ``not``, đệ quy qua and/or/not."""
            if not isinstance(f, dict) or not f:
                return f
            if "and" in f:
                return {"and": [_conv(x) for x in f["and"]]}
            if "or" in f:
                return {"or": [_conv(x) for x in f["or"]]}
            if "not" in f:
                return {"not": _conv(f["not"])}
            if f.get("negate"):
                return {"not": {k: v for k, v in f.items() if k != "negate"}}
            return f

        return eval_filter(df, _conv(flt), q_pos_to_meta, col_map).fillna(False).astype(bool)

    blocks: list[StubBlock | RowGroupBlock | RankingBlock] = []
    n = len(banner_cols)

    # ── FT pre-pass: verbatim → code column "__ft_<idx>" (see ft_codes.py) ──
    # Must run BEFORE slicing sub_dfs so every banner slice carries the column.
    # df is not mutated in place (assign returns a copy).
    ft_ctx: dict[int, tuple[str, list[dict]]] = {}
    _ft_new_cols: dict[str, pd.Series] = {}
    for _idx, _sc in enumerate(stub_configs):
        if _sc.get("filter") or _sc.get("row_group") or _sc.get("type") == "custom_ref":
            continue
        _q = _sc.get("question")
        _m = _get_meta(_q) if _q else None
        if not _m or _m.get("answer_type") != "FT":
            continue
        _src = _resolve(_q)
        if _src not in df.columns:
            continue
        _merged = merge_ft_codes(df[_src], _sc.get("ft_codes"))
        _col = f"__ft_{_idx}"
        _ft_new_cols[_col] = ft_code_series(df[_src], _merged)
        ft_ctx[_idx] = (_col, _merged)
    # ── "Other (specify)" pre-pass: SA/MA stub items with "other_ft" ──────
    # Key = 1 Other code ("13") → sub-rows under that code's row; or several
    # codes "2,3,...,10" → verbatims of all those text columns pooled, sub-rows
    # under the group row with exactly those codes. Only respondents who picked
    # the code count for its column. Each column → code column
    # "__oth_<idx>_<k>_<code>" (see ft_codes.other_pool_values for the merge).
    other_ctx: dict[int, dict[str, tuple[list[str], list[dict], list, frozenset]]] = {}
    for _idx, _sc in enumerate(stub_configs):
        _oft = _sc.get("other_ft")
        if not isinstance(_oft, dict) or not _oft:
            continue
        if _sc.get("row_group") or _sc.get("type") == "custom_ref":
            continue
        _q = _sc.get("question")
        _m = _get_meta(_q) if _q else None
        if not _m or _m.get("answer_type") not in ("SA", "MA"):
            continue
        _ocols = {}
        for _oc in _m.get("rawdata_other_columns") or []:
            _mm = re.search(r"_o(\d+)$", str(_oc))
            if _mm and _oc in df.columns:
                _ocols[_mm.group(1)] = _oc
        for _k, (_key, _cfg) in enumerate(_oft.items()):
            _codes = other_key_codes(_key)
            if not _codes or any(c not in _ocols for c in _codes):
                continue
            _cfg = _cfg if isinstance(_cfg, dict) else {}
            _texts = []
            for _code in _codes:
                if _m.get("answer_type") == "MA":
                    _bin = _ma_col_map(_m.get("rawdata_columns") or []).get(_code)
                    _sel = (pd.to_numeric(df[_bin], errors="coerce") > 0
                            if _bin in df.columns else pd.Series(False, index=df.index))
                else:
                    _src = _resolve(_q)
                    _sel = (pd.to_numeric(df[_src], errors="coerce") == float(_code)
                            if _src in df.columns else pd.Series(False, index=df.index))
                _texts.append(df[_ocols[_code]].where(_sel))
            _merged = merge_ft_codes(other_pool_values(_texts), _cfg.get("ft_codes"))
            _cols = []
            for _code, _t in zip(_codes, _texts):
                _col = f"__oth_{_idx}_{_k}_{_code}"
                _ft_new_cols[_col] = ft_code_series(_t, _merged)
                _cols.append(_col)
            other_ctx.setdefault(_idx, {})[",".join(_codes)] = (
                _cols, _merged, _cfg.get("choices") or [], frozenset(_codes))

    if _ft_new_cols:
        df = df.assign(**_ft_new_cols)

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
                        """Dựng dòng % (kèm sig) cho 1 code của sub-question ref ``Q_r{n}``."""
                        cnts_: dict[int, int]   = {i: _batch[i].get(code, 0) for i in range(n)}
                        pcts_: dict[int, float] = {i: cnts_[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(n)}
                        if is_sub_ma:
                            _bin = _ma_col_map(sub_raw_cols).get(code)
                            sig_ = _compute_sig_marks(_bin, "1", "SA", df, banner_cols, sig_config) if _bin else {}
                        else:
                            sig_ = _sa_sigs.get(code, {})
                        return StubRow(label=_clabel(col_choices, code), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                    def _sr_grp_row(grp_codes: list[str], label: str) -> StubRow:
                        """Dựng dòng group (MA đếm union) kèm sig cho sub-question ref ``Q_r{n}``."""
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
                """Xác định cột df thật cho 1 row code matrix (fallback ``{q_col}_r{rc}``)."""
                return row_col_map.get(rc) or f"{q_col}_r{rc}"

            def _paired_base(sub_df, rc: str) -> int:
                """Base của row *rc* trong *sub_df* (MA: theo cột binary của sub-question; SA: cột row)."""
                sm = next((s for s in q_meta.get("sub_questions", {}).values()
                           if str(s.get("row_index", "")) == rc), None)
                if sub_atype == "MA" and sm:
                    return _base_count_ma(sub_df, sm.get("rawdata_columns", []))
                col = _paired_col(rc)
                return _base_count(sub_df, col) if col in sub_df.columns else 0

            def _paired_cnt(sub_df, rc: str, code: str) -> int:
                """Đếm respondent chọn *code* ở row *rc* trong *sub_df*."""
                sm = next((s for s in q_meta.get("sub_questions", {}).values()
                           if str(s.get("row_index", "")) == rc), None)
                if sub_atype == "MA" and sm:
                    return _code_count_ma(sub_df, sm.get("rawdata_columns", []), code)
                col = _paired_col(rc)
                return _code_count_sc(sub_df, col, code) if col in sub_df.columns else 0

            def _paired_grp_cnt(sub_df, rc: str, codes: list[str]) -> int:
                """Count net/combine cho 1 row matrix: MA đếm mỗi respondent
                1 lần (union); SA thì các code loại trừ nhau nên cộng thẳng."""
                sm = next((s for s in q_meta.get("sub_questions", {}).values()
                           if str(s.get("row_index", "")) == rc), None)
                if sub_atype == "MA" and sm:
                    return _code_count_ma_union(sub_df, sm.get("rawdata_columns", []), codes)
                return sum(_paired_cnt(sub_df, rc, c) for c in codes)

            def _paired_base_at(i: int):
                """Base của cột banner *i*: 1 row → base row đó; nhóm row → cộng dồn base; khác → 0."""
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
                    def _p_col_fn(bc):
                        """Nguồn data cho cột banner *bc* khi test sig: SA → tên cột của row;
                        MA → bảng 0/1 (1 cột / code) của row đó; None nếu không phải 1 row đơn."""
                        if bc.matrix_row_code is None:
                            return None
                        if sub_atype == "MA":
                            sm = next((s for s in q_meta.get("sub_questions", {}).values()
                                       if str(s.get("row_index", "")) == bc.matrix_row_code), None)
                            if not sm:
                                return None
                            cm = {c: col for c, col in _ma_col_map(sm.get("rawdata_columns", [])).items()
                                  if col in df.columns}
                            if not cm:
                                return None
                            num = df[list(cm.values())].apply(pd.to_numeric, errors="coerce")
                            ans = num.notna().any(axis=1)
                            return pd.DataFrame({
                                c: ((pd.to_numeric(df[cm[c]], errors="coerce") == 1) if c in cm
                                    else pd.Series(False, index=df.index)).astype(float).where(ans)
                                for c in _p_scodes})
                        return row_col_map.get(bc.matrix_row_code) or f"{q_col}_r{bc.matrix_row_code}"
                    _p_sigs = _compute_sig_paired_mode(_p_scodes, banner_cols, df, _p_col_fn, sig_config)

                    def _p_cnt_for_code(code: str) -> dict[int, int]:
                        """Count của *code* cho mọi cột banner (nhóm row → cộng dồn các row)."""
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
                        """Dựng dòng % (kèm sig paired mode) cho 1 code."""
                        cnts_ = _p_cnt_for_code(code)
                        pcts_ = {i: cnts_[i] / paired_bases[i] if paired_bases[i] else 0.0 for i in range(n)}
                        sig_  = _p_sigs.get(code, {})
                        return StubRow(label=_clabel(col_choices, code), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                    def _p_grp_row(grp_codes: list[str], label: str) -> StubRow:
                        """Dựng dòng group ở paired mode (không có sig) từ *grp_codes* với nhãn *label*."""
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
                row_label    = _rlabel(sub_meta.get("row_label", sub_col))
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
                    elif stat == "percent" and atype == "Matrix_NUM" and not col_choices:
                        # Matrix_NUM row = a number per respondent: like NUM,
                        # one row per distinct value (largest first), or bins
                        # via "num_quantile" / range groups in "choices".
                        _mn_all = pd.to_numeric(df[sub_col], errors="coerce").dropna()
                        _mn_codes = [str(int(v)) if float(v).is_integer() else str(v)
                                     for v in sorted(_mn_all.unique(), reverse=True)]

                        def _mn_row(vals: list[str], label: str, rtype: str, code=None) -> StubRow:
                            """Dòng % respondent có giá trị thuộc *vals* ở row matrix này."""
                            tg = [float(v) for v in vals]
                            cnts = {i: _wsum(sub_dfs[i], pd.to_numeric(sub_dfs[i][sub_col],
                                                                       errors="coerce").isin(tg))
                                    for i in range(n)}
                            pcts = {i: cnts[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(n)}
                            return StubRow(label=label, row_type=rtype, counts=cnts, values=pcts, code=code)

                        _cfg_mn = sc.get("choices", [])
                        if _is_unified_choices(_cfg_mn):
                            sub_rows.extend(_render_unified_choices_rows(
                                _cfg_mn, _mn_codes, set(_mn_codes),
                                lambda v: _mn_row([v], v, "percent", v),
                                lambda vs, lb: _mn_row(vs, lb, "group"),
                            ))
                        elif sc.get("num_quantile"):
                            for vs, lb in _quantile_num_groups(_mn_all, int(sc["num_quantile"])):
                                sub_rows.append(_mn_row(vs, lb, "group"))
                        else:
                            for v in _mn_codes:
                                sub_rows.append(_mn_row([v], v, "percent", v))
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
                            """Dựng dòng % (kèm sig) cho 1 code của 1 sub-question matrix."""
                            cnts_: dict[int, int]   = {i: _batch[i].get(code, 0) for i in range(n)}
                            pcts_: dict[int, float] = {i: cnts_[i] / sub_bases[i] if sub_bases[i] else 0.0 for i in range(n)}
                            if is_sub_ma:
                                _bin = _ma_col_map(sub_raw_cols).get(code)
                                sig_ = _compute_sig_marks(_bin, "1", "SA", df, banner_cols, sig_config) if _bin else {}
                            else:
                                sig_ = _sa_sigs.get(code, {})
                            return StubRow(label=_clabel(col_choices, code), row_type="percent", counts=cnts_, values=pcts_, sig_marks=sig_, code=code)

                        def _mx_grp_row(grp_codes: list[str], label: str) -> StubRow:
                            """Dựng dòng group (MA đếm union) kèm sig cho 1 sub-question matrix."""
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
                            # Matrix_NUM holds real numbers: stats use the raw
                            # values, no factor needed (factor is for SA scales).
                            if not _mf and atype != "Matrix_NUM":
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
                        # 0/1 "ranked at any position" per respondent (NaN =
                        # ranked nothing) — the same indicator the % shows, so
                        # sig tests exactly these percentages.
                        _rk = pd.concat([pd.to_numeric(df[c], errors="coerce")
                                         for c in rank_cols if c in df.columns], axis=1)
                        _rk_ok = _rk.notna().any(axis=1)

                        def _any_hit(codes_: list[str]) -> pd.Series:
                            """1 khi respondent xếp hạng ít nhất 1 code trong *codes_* (NaN nếu không xếp gì)."""
                            return _rk.isin([float(c) for c in codes_]).any(axis=1) \
                                .astype(float).where(_rk_ok)

                        def _any_sig(codes_list: list[list[str]]) -> list[dict]:
                            """Sig cho từng nhóm code (mỗi phần tử 1 dòng) trên chỉ báo "xếp ở bất kỳ vị trí nào"."""
                            opts_ = SigOptions.from_config(sig_config)
                            if not opts_.enabled or not codes_list:
                                return [{} for _ in codes_list]
                            fr = pd.concat([_any_hit(cs) for cs in codes_list], axis=1)
                            return run_sig(banner_cols, opts_, frame_sampler(fr, _weights(df)),
                                           len(codes_list))

                        _any_code_sig = dict(zip(sorted_codes, _any_sig([[c] for c in sorted_codes])))

                        def _any_pct_row(code: str) -> StubRow:
                            """Dòng % xếp hạng *code* ở bất kỳ vị trí nào."""
                            cnts = {i: _code_count_rank_any(sub_dfs[i], rank_cols, code) for i in range(n)}
                            pcts = {i: cnts[i] / any_bases[i] if any_bases[i] else 0.0 for i in range(n)}
                            return StubRow(label=_clabel(choices_i18n, code), row_type="percent",
                                           counts=cnts, values=pcts,
                                           sig_marks=_any_code_sig.get(code, {}), code=code)

                        def _any_grp_row(grp_codes: list[str], label: str) -> StubRow:
                            """Dòng group: % xếp hạng ít nhất 1 code của nhóm (đếm mỗi người 1 lần)."""
                            hit = _any_hit(grp_codes) == 1
                            cnts = {i: _wsum(sub_dfs[i], hit.loc[sub_dfs[i].index]) for i in range(n)}
                            pcts = {i: cnts[i] / any_bases[i] if any_bases[i] else 0.0 for i in range(n)}
                            return StubRow(label=label, row_type="group", counts=cnts, values=pcts,
                                           sig_marks=_any_sig([grp_codes])[0])

                        _choices_cfg_any = sc.get("choices", [])
                        if _is_unified_choices(_choices_cfg_any):
                            any_rows.extend(_render_unified_choices_rows(
                                _choices_cfg_any, sorted_codes, set(choices_i18n),
                                _any_pct_row, _any_grp_row,
                            ))
                        else:
                            for code in _resolve_display_codes(sorted_codes, _choices_cfg_any):
                                any_rows.append(_any_pct_row(code))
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

        # ── FT (freetext) question — verbatims coded by the pre-pass ──────────
        # Each normalised verbatim (case/whitespace-insensitive) has a stable
        # code ("ft_codes"); "choices" groups net/combine them like SA codes.
        # Row order: saved "choices" order, unseen verbatims appended at the end
        # (see ft_codes.ft_render_plan). Sig works as for an SA column.
        if atype == "FT":
            ft_col, ft_merged = ft_ctx.get(q_idx - 1, (None, None))
            if ft_col is None:
                continue
            ft_labels = {str(e["code"]): e["text"] for e in ft_merged}
            ft_codes_all = list(ft_labels)
            ft_bases = _bases(lambda i: _base_count(sub_dfs[i], ft_col), range(n), df)
            ft_batch = [_code_counts_sc_batch(sub_dfs[i], ft_col, ft_codes_all) for i in range(n)]
            ft_sigs = _compute_sig_for_col(ft_col, ft_codes_all, df, banner_cols, sig_config)

            def _ft_row(codes: list[str], label: str, row_type: str, sig: dict,
                        code: "str | None" = None) -> StubRow:
                """Dòng % cho hợp các code *codes* của câu FT."""
                cnts_ = {i: sum(ft_batch[i][c] for c in codes) for i in range(n)}
                pcts_ = {i: cnts_[i] / ft_bases[i] if ft_bases[i] else 0.0 for i in range(n)}
                return StubRow(label=label, row_type=row_type, counts=cnts_,
                               values=pcts_, sig_marks=sig, code=code)

            ft_rows: list[StubRow] = []
            for stat in req_stats:
                if stat == "base":
                    ft_rows.extend(_base_rows(ft_bases, df))
                elif stat == "percent":
                    for item in ft_render_plan(sc.get("choices"), ft_merged):
                        if item[0] == "code":
                            c = item[1]
                            ft_rows.append(_ft_row([c], ft_labels[c], "percent",
                                                   ft_sigs.get(c, {}), code=c))
                            continue
                        _, g_label, g_codes, g_type = item
                        ft_rows.append(_ft_row(
                            g_codes, g_label, "group",
                            _compute_sig_group(ft_col, g_codes, df, banner_cols, sig_config)))
                        if g_type == "netted":
                            for c in g_codes:
                                ft_rows.append(_ft_row([c], ft_labels[c], "percent",
                                                       ft_sigs.get(c, {}), code=c))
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
            """Ký tự sig cho 1 code, định tuyến đúng cột (MA: cột binary của code; khác: ``q_col``)."""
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
                    """Dựng dòng % cho 1 giá trị số *val_str* của câu NUM (không sig)."""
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
                    """Dựng dòng group cho câu NUM: % respondent có giá trị thuộc *grp_vals* (không sig)."""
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

                _pct_start   = len(rows)
                _grp_codes: dict[int, frozenset] = {}   # id(group row) → its codes (Other pooling)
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
                    """Count/% cho hợp các code trong *target* (dòng tổng hợp group); MA đếm union."""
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
                    """Dựng 1 StubRow percent (kèm sig) cho 1 code."""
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
                        """Dựng dòng group (net/combine) kèm sig cho câu SA/MA từ *grp_codes*."""
                        g_cnts, g_pcts = _cnt_pct_union(grp_codes)
                        g_sig = (_compute_sig_ma_group(ma_raw_cols, grp_codes, df, banner_cols, sig_config)
                                 if is_ma else
                                 _compute_sig_group(q_col, grp_codes, df, banner_cols, sig_config))
                        _row = StubRow(label=label, row_type="group", counts=g_cnts,
                                       values=g_pcts, sig_marks=g_sig)
                        _grp_codes[id(_row)] = frozenset(str(c) for c in grp_codes)
                        return _row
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
                        _grp_codes[id(rows[-1])] = frozenset(grp_codes)
                        if grp.get("type", "combine") == "netted":
                            for code in grp_codes:
                                rows.append(_sa_pct_row(code))

                    for code in display_codes:
                        rows.append(_sa_pct_row(code))

                _oth = other_ctx.get(q_idx - 1)
                if _oth:
                    rows[_pct_start:] = _insert_other_rows(
                        rows[_pct_start:], _oth, sub_dfs, bases, n, _grp_codes)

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
