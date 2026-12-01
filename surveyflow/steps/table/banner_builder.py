"""Dựng định nghĩa các cột banner (header) từ cấu hình datatable.json.

Mỗi cột banner là 1 ``BannerColumn`` mang mask boolean respondent + nhãn/ký tự
dùng cho header và sig test. Module cũng cung cấp các primitive lọc độc lập
(``get_meta``, ``make_mask``, ``eval_filter``) để ``TableStep.compute()`` dùng
cho field ``"filter"`` cấp table, và ``nest_banner_with_matrix_rows`` cho
``banner_matrix``.
"""
from __future__ import annotations

import itertools
from dataclasses import dataclass, field
import pandas as pd


# ── Module-level utilities ─────────────────────────────────────────────────────

def _sub_col_for_row(meta: dict | None, row_code: str, fallback: str) -> str:
    """Tìm tên cột df thực tế của 1 row matrix từ ``sub_questions.rawdata_columns``.

    Parameters
    ----------
    meta : dict | None
        Metadata của câu matrix (có ``sub_questions``); None/rỗng → trả fallback.
    row_code : str
        Mã row, so khớp (dạng chuỗi) với ``row_index`` của sub-question.
    fallback : str
        Tên cột dùng khi không tìm thấy (VD ``"{q}_r{code}"``).

    Returns
    -------
    str
        ``rawdata_columns[0]`` của sub-question khớp; nếu sub-question không có
        rawdata_columns thì dùng ``label`` của nó; không khớp → ``fallback``.
    """
    if not meta:
        return fallback
    for sm in meta.get("sub_questions", {}).values():
        if str(sm.get("row_index", "")) == str(row_code):
            rc = sm.get("rawdata_columns", [])
            return rc[0] if rc else sm.get("label", fallback)
    return fallback


def _ma_col_map(rawdata_cols: list[str]) -> dict[str, str]:
    """Map choice_code (str) → cột binary trong df, suy ra từ rawdata_columns.

    Example
    -------
    ["S12_1", "S12_2", "S12_9"]  →  {"1": "S12_1", "2": "S12_2", "9": "S12_9"}

    Dùng hậu tố sau dấu gạch dưới cuối cùng làm khoá code. Cột có hậu tố không
    thuần số (VD cột open-text ``_o9``) bị bỏ qua — với 1 ngoại lệ: cột
    multiplenumber mang tiền tố ``n`` ở hậu tố (``D5_n1`` → code ``"1"``, xem
    ``_patch_multiplenumber_headers`` trong export_parser.py để biết lý do) —
    hậu tố số thuần của MA không bao giờ bắt đầu bằng ``n``, nên cả 2 quy ước
    được xử lý ở đây mà không nhập nhằng.

    Parameters
    ----------
    rawdata_cols : list[str]
        ``rawdata_columns`` của câu hỏi trong metadata.

    Returns
    -------
    dict[str, str]
        ``{code: tên cột}``.
    """
    result: dict[str, str] = {}
    for col in rawdata_cols:
        parts = col.rsplit("_", 1)
        if len(parts) != 2:
            continue
        suffix = parts[1]
        code = suffix[1:] if suffix.startswith("n") and suffix[1:].isdigit() else suffix
        if code.isdigit():
            result[code] = col
    return result


def _letter(i: int) -> str:
    """Đổi chỉ số cột sang ký tự sig kiểu Excel: 0→A, 1→B, …, 25→Z, 26→AA, …

    Parameters
    ----------
    i : int
        Chỉ số bắt đầu từ 0.

    Returns
    -------
    str
        Ký tự cột viết HOA.
    """
    letters = []
    n = i + 1
    while n > 0:
        n, r = divmod(n - 1, 26)
        letters.append(chr(65 + r))
    return "".join(reversed(letters))


# ── Standalone filter/mask primitives ───────────────────────────────────────────
#
# Pulled out of build_banner()'s closures (which still delegate to these via
# thin local wrappers, so every existing call site inside build_banner is
# unchanged) so TableStep.compute() can also call eval_filter() directly —
# to evaluate a whole TABLE's "filter" field (datatable.json, restricting
# that table's entire respondent population, not just one banner column)
# before build_banner()/compute_table() ever run. Same reason custom_ref
# choices already used this exact filter schema for a per-column scope.

def get_meta(q_ref: str, q_pos_to_meta: dict | None, col_map: dict | None) -> dict:
    """Trả về metadata của 1 câu hỏi (dict rỗng nếu không tìm thấy).

    Tra theo ``q_ref`` trước, rồi theo tên cột đã resolve qua ``col_map``.

    Parameters
    ----------
    q_ref : str
        Mã câu hỏi (label, VD ``"Q1"``).
    q_pos_to_meta : dict | None
        Map mã câu hỏi → entry metadata; None/rỗng → trả {}.
    col_map : dict | None
        Map mã câu hỏi → tên cột df chính; None = dùng nguyên ``q_ref``.

    Returns
    -------
    dict
        Entry metadata, hoặc {}.
    """
    if not q_pos_to_meta:
        return {}
    resolved = col_map[q_ref] if col_map and q_ref in col_map else q_ref
    return q_pos_to_meta.get(q_ref) or q_pos_to_meta.get(resolved) or {}


def make_mask(df: pd.DataFrame, q_ref: str, value: int | None, values: list | None,
              q_pos_to_meta: dict | None = None, col_map: dict | None = None) -> pd.Series:
    """Dựng mask respondent cho 1 điều kiện (1 banner group hoặc 1 lá filter).

    Đọc rawdata_columns từ q_pos_to_meta — không hardcode quy ước tên cột.

    SA / NUM  : 1 cột chính, lọc bằng phép bằng / isin.
    MA binary : các cột binary theo từng choice lấy từ rawdata_columns (giá trị == 1).

    Được gọi bởi ``build_banner`` (qua wrapper ``_make_mask``) và ``eval_filter``.

    Parameters
    ----------
    df : pd.DataFrame
        rawdata.
    q_ref : str
        Mã câu hỏi.
    value : int | None
        1 code duy nhất; ưu tiên hơn ``values`` khi khác None.
    values : list | None
        Danh sách code (OR). MA: chọn ít nhất 1 code; SA: ``isin``.
    q_pos_to_meta : dict | None, optional
        Map mã câu hỏi → metadata. Mặc định None (coi như SA, dùng cột resolve).
    col_map : dict | None, optional
        Map mã câu hỏi → tên cột df chính. Mặc định None.

    Returns
    -------
    pd.Series
        Mask boolean theo index của df; toàn False nếu không có value/values,
        cột không tồn tại, hoặc (MA) code không có cột tương ứng.
    """
    meta         = get_meta(q_ref, q_pos_to_meta, col_map)
    atype        = meta.get("answer_type", "SA")
    rawdata_cols = meta.get("rawdata_columns", [])

    if atype == "MA":
        col_for_code = _ma_col_map(rawdata_cols)
        if value is not None:
            c = col_for_code.get(str(value))
            if c and c in df.columns:
                return pd.to_numeric(df[c], errors="coerce").fillna(0) == 1
            return pd.Series(False, index=df.index)
        elif values:
            mask = pd.Series(False, index=df.index)
            for v in values:
                c = col_for_code.get(str(v))
                if c and c in df.columns:
                    mask = mask | (pd.to_numeric(df[c], errors="coerce").fillna(0) == 1)
            return mask
        return pd.Series(False, index=df.index)

    else:  # SA / NUM / etc.
        resolved = col_map[q_ref] if col_map and q_ref in col_map else q_ref
        col = rawdata_cols[0] if rawdata_cols else resolved
        if not col or col not in df.columns:
            return pd.Series(False, index=df.index)
        wanted = [value] if value is not None else list(values or [])
        if not wanted:
            return pd.Series(False, index=df.index)
        # Compare numerically when every wanted value is a number, so codes
        # stored as text ("1", "1.0") in rawdata still match 1.
        try:
            nums = [float(v) for v in wanted]
        except (TypeError, ValueError):
            return df[col].isin(wanted)
        return pd.to_numeric(df[col], errors="coerce").isin(nums)


def eval_filter(df: pd.DataFrame, flt: dict | None,
                q_pos_to_meta: dict | None = None, col_map: dict | None = None) -> pd.Series:
    """Đánh giá 1 biểu thức filter thành mask boolean respondent. Đệ quy, lồng
    sâu tuỳ ý (con "and"/"or" của 1 filter có thể lại là filter "and"/"or").

    Hỗ trợ:
      {"and": [<filter>, ...]}
      {"or":  [<filter>, ...]}
      {"question": Q, "codes": [c, ...], "op": "any"|"all"}
      {"question": Q, "range": [lo, hi]}   (số, bao gồm 2 đầu, null = không chặn)
      {"not": <filter>}

    ``None``/``{}`` trả về mask toàn True (không lọc) — an toàn để gọi vô điều
    kiện, VD ``eval_filter(df, cfg.get("filter"), ...)``.

    Được dùng cho field ``"filter"`` cấp table (``TableStep.compute()``), cho
    choices của ``_custom_defs``/``custom_ref`` (qua ``build_banner``).
    ``codes`` được ép sang int. ``op: "all"`` chỉ có tác dụng với câu MA (phải
    chọn hết các code; thiếu cột của 1 code → toàn False); các trường hợp khác
    đi qua ``make_mask`` (OR). ``range`` trên cột không tồn tại → toàn False.

    Parameters
    ----------
    df : pd.DataFrame
        rawdata.
    flt : dict | None
        Biểu thức filter theo cú pháp ở trên.
    q_pos_to_meta : dict | None, optional
        Map mã câu hỏi → metadata. Mặc định None.
    col_map : dict | None, optional
        Map mã câu hỏi → tên cột df chính. Mặc định None.

    Returns
    -------
    pd.Series
        Mask boolean theo index của df.

    Raises
    ------
    KeyError
        Lá filter thiếu key ``"question"``.
    ValueError
        Một phần tử ``codes`` không ép được sang int.
    """
    if not flt:
        return pd.Series(True, index=df.index)
    if "and" in flt:
        mask = pd.Series(True, index=df.index)
        for sub in flt["and"]:
            mask = mask & eval_filter(df, sub, q_pos_to_meta, col_map)
        return mask
    if "or" in flt:
        mask = pd.Series(False, index=df.index)
        for sub in flt["or"]:
            mask = mask | eval_filter(df, sub, q_pos_to_meta, col_map)
        return mask
    if "not" in flt:
        return ~eval_filter(df, flt["not"], q_pos_to_meta, col_map)
    q_ref = flt["question"]
    if "range" in flt:
        # numeric range, inclusive: {"question": "AGE", "range": [18, 24]};
        # null bound = open ({"range": [55, null]} → 55 and above)
        lo, hi = (list(flt["range"]) + [None, None])[:2]
        meta = get_meta(q_ref, q_pos_to_meta, col_map)
        cols = meta.get("rawdata_columns") or []
        col = cols[0] if cols else (col_map[q_ref] if col_map and q_ref in col_map else q_ref)
        if col not in df.columns:
            return pd.Series(False, index=df.index)
        x = pd.to_numeric(df[col], errors="coerce")
        mask = x.notna()
        if lo is not None:
            mask &= x >= float(lo)
        if hi is not None:
            mask &= x <= float(hi)
        return mask
    codes = [int(c) for c in flt.get("codes", [])]
    op    = flt.get("op", "any")
    meta  = get_meta(q_ref, q_pos_to_meta, col_map)
    if meta.get("answer_type") == "MA" and op == "all":
        rawdata_cols = meta.get("rawdata_columns", [])
        col_for_code = _ma_col_map(rawdata_cols)
        all_mask = pd.Series(True, index=df.index)
        for c in codes:
            col = col_for_code.get(str(c))
            if col and col in df.columns:
                all_mask = all_mask & (pd.to_numeric(df[col], errors="coerce").fillna(0) == 1)
            else:
                return pd.Series(False, index=df.index)
        return all_mask
    return make_mask(df, q_ref, value=None, values=codes,
                     q_pos_to_meta=q_pos_to_meta, col_map=col_map)


@dataclass
class BannerColumn:
    """1 cột banner (header) của data table: mask respondent + nhãn + ký tự sig.

    Được sinh bởi ``build_banner`` / ``nest_banner_with_matrix_rows`` và dùng
    trong ``table_generator`` (tính bảng) và ``sig_test.run_sig`` (sig test).

    Quy tắc hiển thị header:
    level_labels = []                 → thường: group(5) / detail(6)
    level_labels = ["A"]              → 2 cấp: group(5) / A(6) / detail(7)
    level_labels = ["A","B","C","D"]  → 5 cấp: group(5)/A(6)/B(7)/C(8)/D(9)/detail(10)

    Nhóm sig test: các cột được so với nhau trong cùng bucket
    (group_label, level_labels[0], …, level_labels[-1]).

    Attributes
    ----------
    group_label : str
        VD "Q1 x Q2 x Q3" — khoá nhóm sig test, hiện ở dòng group của header.
    subgroup_label : str
        Nhãn lá/chi tiết, luôn hiện ở dòng DETAIL.
    letter : str
        Ký tự sig A, B, C … — reset khi cấp ngoài cùng đổi; "" với cột Total chung.
    mask : pd.Series
        Mask boolean respondent thuộc cột này.
    is_total : bool
        True → cột Total chung, bị loại khỏi sig test. Mặc định False.
    level_labels : list[str]
        Nhãn các cấp trung gian giữa group và detail. Mặc định [].
    matrix_row_code : str | None
        1 row matrix → paired mode. Mặc định None.
    matrix_row_codes : list[str] | None
        Nhiều row → stacked paired mode. Mặc định None.
    from_total : bool
        True nếu cột được sinh từ cột Total gốc (``banner_matrix``). Mặc định False.
    is_group_total : bool
        Cột lá "Total" do ``show_total`` thêm vào (dùng cho tuỳ chọn
        ``sig_total``). Mặc định False.
    """
    group_label:     str       # e.g. "Q1 x Q2 x Q3" — sig test grouping key
    subgroup_label:  str        # leaf/detail label, always shown in DETAIL row
    letter:          str        # A, B, C … resets when outermost level changes
    mask:            pd.Series
    is_total:        bool       = False   # True → excluded from sig test
    level_labels:    list[str]  = field(default_factory=list)
    matrix_row_code:  str | None       = None  # single row → paired mode
    matrix_row_codes: list[str] | None = None  # multiple rows → stacked paired mode
    from_total:       bool             = False  # True if derived from the Total base column
    is_group_total:   bool             = False  # leaf "Total" added by show_total (sig_total option)

    def to_dict(self) -> dict:
        """Dạng serialize được cho JSON/preview API.

        Loại các field không serialize được: ``mask`` (pd.Series) và các field
        paired-mode ``matrix_row_code`` / ``matrix_row_codes`` (chi tiết render
        xlsx nội bộ, consumer không cần). Cũng không xuất ``from_total`` /
        ``is_group_total``.

        Returns
        -------
        dict
            ``{"label", "group_label", "level_labels", "letter", "is_total",
            "n"}`` với ``n`` = số respondent trong mask (không trọng số).
        """
        return {
            "label":        self.subgroup_label,
            "group_label":  self.group_label,
            "level_labels": self.level_labels,
            "letter":       self.letter,
            "is_total":     self.is_total,
            "n":            int(self.mask.sum()),
        }

    # Header display rules:
    # level_labels = []                 → plain: group(5) / detail(6)
    # level_labels = ["A"]              → 2-level: group(5) / A(6) / detail(7)
    # level_labels = ["A","B","C","D"]  → 5-level: group(5)/A(6)/B(7)/C(8)/D(9)/detail(10)
    #
    # Sig-test grouping: columns are compared within the same
    # (group_label, level_labels[0], …, level_labels[-1]) bucket.


def build_banner(
    config: dict,
    df: pd.DataFrame,
    col_map: dict[str, str] | None = None,
    q_pos_to_meta: dict[str, dict] | None = None,
    custom_defs: dict[str, list] | None = None,
) -> list[BannerColumn]:
    """Trả về 1 BannerColumn cho mỗi subgroup banner định nghĩa trong config.

    Được table step gọi cho từng table item. Duyệt ``config["banner"]`` và xử
    lý từng loại entry theo thứ tự ưu tiên: ``custom_ref`` → Total trần (không
    ``groups``/``question``/``cross``; bị ẩn nếu có entry nào ``show_total``) →
    ``cross`` (tích Descartes N chiều) → ``use_matrix_rows`` → ``levels`` /
    ``show_total`` (lồng nhiều cấp) → ``groups`` thường (1 câu, cross-tab thủ
    công qua ``conditions``, hoặc Total có điều kiện qua ``"is_total": true``).
    ``group_label`` = ``"{question} - {label}"`` khi entry có ``question``,
    ngược lại = ``label``.

    Parameters
    ----------
    config : dict
        Table item trong datatable.json; đọc key ``"banner"``.
    df : pd.DataFrame
        rawdata (đã áp filter cấp table nếu có).
    col_map : dict[str, str] | None, optional
        Map mã câu hỏi (``"Q1"``) → tên cột df chính. Dựng bởi
        ``_build_lookup_maps``; khi ``None`` dùng nguyên mã câu hỏi.
    q_pos_to_meta : dict[str, dict] | None, optional
        Map mã câu hỏi → entry metadata đầy đủ. Cần để xử lý đúng MA binary và
        tra nhãn choice.
    custom_defs : dict[str, list] | None, optional
        Map tên def trong ``_custom_defs`` → list choices (mỗi choice có
        ``label`` và ``filter``); dùng cho entry/level ``custom_ref``. None =
        không có def nào (custom_ref sinh 0 cột).

    Returns
    -------
    list[BannerColumn]
        Các cột banner theo thứ tự hiển thị.

    Raises
    ------
    KeyError
        Entry thiếu key bắt buộc (VD ``label`` của entry/group/choice,
        ``question`` của entry ``groups`` không có ``conditions``).
    """

    def _resolve(q: str) -> str:
        """Đổi mã câu hỏi q sang tên cột df chính (qua col_map, nếu không có thì giữ nguyên)."""
        return col_map[q] if col_map and q in col_map else q

    def _get_meta(q_ref: str) -> dict:
        """Trả về metadata của câu q_ref (dict rỗng nếu không tìm thấy)."""
        return get_meta(q_ref, q_pos_to_meta, col_map)

    def _make_mask(q_ref: str, value: int | None, values: list | None) -> pd.Series:
        """Dựng mask respondent cho 1 banner group (q_ref, value/values) — xem make_mask() cấp module."""
        return make_mask(df, q_ref, value, values, q_pos_to_meta, col_map)

    def _answered_mask(q_ref: str) -> pd.Series:
        """Trả về mask các respondent đã trả lời câu q_ref (bất kỳ đáp án nào).

        Dùng cho sub-column Total của show_total: gồm mọi người có câu trả lời
        hợp lệ cho câu đó, bất kể chọn choice nào.

        SA  : cột chính không null.
        MA  : ít nhất 1 cột binary choice == 1.
        Cột không tồn tại (không phải MA) → fallback toàn True (mọi respondent).
        """
        meta         = _get_meta(q_ref)
        atype        = meta.get("answer_type", "SA")
        rawdata_cols = meta.get("rawdata_columns", [])

        if atype == "MA":
            mask = pd.Series(False, index=df.index)
            for c in rawdata_cols:
                if c in df.columns:
                    mask = mask | (pd.to_numeric(df[c], errors="coerce").fillna(0) == 1)
            return mask
        else:
            col = rawdata_cols[0] if rawdata_cols else _resolve(q_ref)
            if col and col in df.columns:
                return df[col].notna()
            return pd.Series(True, index=df.index)   # fallback: all respondents

    def _code_label(q_ref: str, code: int) -> str:
        """Tra nhãn hiển thị của choice code thuộc câu q_ref từ metadata (ưu tiên en, rồi vi; không có → str(code))."""
        meta = _get_meta(q_ref)
        if not meta:
            return str(code)
        langs = meta.get("choices_i18n", {}).get(str(code), {})
        return langs.get("en") or langs.get("vi") or next(iter(langs.values()), str(code))

    def _eval_filter(flt: dict) -> pd.Series:
        """Đánh giá biểu thức filter flt thành mask boolean respondent — xem
        eval_filter() cấp module (lồng and/or, op any/all)."""
        return eval_filter(df, flt, q_pos_to_meta, col_map)

    def _expand_with_levels(entry: dict, group_label: str) -> list[BannerColumn]:
        """Xử lý banner entry có ``levels`` (lồng nhiều cấp) hoặc ``show_total``.

        Phản chiếu logic JS ``buildBannerTree`` / ``buildLevelChildren`` /
        ``getLeafs`` trong *datatable-editor.html* để Python và preview trên
        trình duyệt sinh ra cấu trúc cột giống hệt nhau.

        Tham số: ``entry`` = banner entry (dict) trong datatable.json;
        ``group_label`` = nhãn group đã tính sẵn cho mọi cột sinh ra. Trả về
        list[BannerColumn]. Ký tự sig đánh liên tục A, B, C… cho toàn entry.
        Cột Total của show_total cấp 1 dùng mask "đã trả lời câu cấp 1"; Total
        ở các cấp sau dùng mask của cha. Cấp có ``type: "custom_ref"`` mở rộng
        theo choices của def tương ứng.

        Định dạng datatable.json
        ---------------------
        ::

            {
                "label":      "Store Type",
                "question":   "Q2",
                "groups":     [{"label": "Super", "value": 1}, ...],   # Lv1
                "show_total": true,                                      # add Total before Lv1
                "levels": [
                    {
                        "question":   "Q3",
                        "label":      "City",
                        "groups":     [{"label": "HCM", "value": 1}, ...],  # Lv2
                        "show_total": true                               # add Total before Lv2
                    },
                    ...   # Lv3, Lv4, Lv5 …
                ]
            }

        Ánh xạ cây → ``BannerColumn``
        --------------------------------
        * độ sâu 0 (label của item gốc)       → ``group_label``
        * độ sâu 1 … N-1 (trung gian)         → ``level_labels[0 … N-2]``
        * độ sâu N (lá / group sâu nhất)      → ``subgroup_label``

        Mask là giao của mọi filter group tổ tiên.
        """
        lv1_q       = entry.get("question", "")
        lv1_groups  = entry.get("groups", [])
        levels      = entry.get("levels", [])
        show_total1 = entry.get("show_total", False)

        result:  list[BannerColumn] = []
        counter: list[int]          = [0]

        def _recurse(
            parent_mask: pd.Series,
            remaining:   list[dict],
            path:        list[str],
            leaf_total:  bool = False,
        ) -> None:
            """Duyệt đệ quy các cấp còn lại (remaining), giao mask cha và thêm BannerColumn ở lá.

            path = nhãn các cấp đã đi qua; leaf_total=True đánh dấu cột lá là Total của show_total.
            """
            if not remaining:
                result.append(BannerColumn(
                    group_label    = group_label,
                    subgroup_label = path[-1] if path else (entry.get("label") or group_label),
                    letter         = _letter(counter[0]),
                    mask           = parent_mask,
                    is_total       = False,
                    level_labels   = path[:-1] if path else [],
                    is_group_total = leaf_total,
                ))
                counter[0] += 1
                return

            lv   = remaining[0]
            rest = remaining[1:]

            if lv.get("type") == "custom_ref":
                for choice in (custom_defs or {}).get(lv.get("ref", ""), []):
                    flt    = choice.get("filter", {})
                    c_mask = parent_mask & (_eval_filter(flt) if flt else pd.Series(True, index=df.index))
                    _recurse(c_mask, rest, path + [choice["label"]])
                return

            lq     = lv.get("question", "")
            lgrps  = lv.get("groups", [])
            show_t = lv.get("show_total", False)

            if show_t and lgrps:
                _recurse(parent_mask, rest, path + ["Total"], leaf_total=True)

            if not lgrps:
                _recurse(parent_mask, rest, path + [lv.get("label") or lq])
            else:
                for g in lgrps:
                    g_mask = parent_mask & _make_mask(lq, g.get("value"), g.get("values"))
                    _recurse(g_mask, rest, path + [g["label"]])

        all_rows = pd.Series(True, index=df.index)

        if show_total1 and lv1_groups:
            _recurse(_answered_mask(lv1_q), levels, ["Total"], leaf_total=True)

        if not lv1_groups:
            _recurse(all_rows, levels, [])
        else:
            for g in lv1_groups:
                g_mask = _make_mask(lv1_q, g.get("value"), g.get("values"))
                _recurse(g_mask, levels, [g["label"]])

        return result

    # If any question-level entry has show_total=True, each question already produces
    # its own Total sub-column → suppress the global Total to avoid a redundant column.
    # Mirrors the same hasShowTotal logic in datatable-editor.html buildBannerTree.
    _has_show_total = any(e.get("show_total") for e in config.get("banner", []))

    columns: list[BannerColumn] = []

    for entry in config.get("banner", []):
        # Prefix group_label with question label when a single question is referenced
        if "question" in entry:
            group_label = f"{entry['question']} - {entry['label']}"
        else:
            group_label = entry["label"]

        # ── custom_ref — expand using _custom_defs choices ────────────────────
        # Entry: {"type": "custom_ref", "ref": "Users", "label": "...", "levels": [...]}
        # Each choice in the def becomes a BannerColumn (or nested columns when levels present).
        if entry.get("type") == "custom_ref":
            ref_choices = (custom_defs or {}).get(entry.get("ref", ""), [])
            levels      = entry.get("levels", [])
            result_ref: list[BannerColumn] = []
            counter_ref: list[int]         = [0]

            def _recurse_ref(
                parent_mask: pd.Series,
                remaining:   list,
                path:        list[str],
                leaf_total:  bool = False,
            ) -> None:
                """Như _recurse nhưng cho entry custom_ref: duyệt các cấp remaining, thêm cột ở lá.

                leaf_total=True đánh dấu cột lá là Total của show_total (is_group_total,
                dùng cho tuỳ chọn sig_total), giống _recurse.
                """
                if not remaining:
                    result_ref.append(BannerColumn(
                        group_label    = group_label,
                        subgroup_label = path[-1] if path else group_label,
                        letter         = _letter(counter_ref[0]),
                        mask           = parent_mask,
                        is_total       = False,
                        level_labels   = path[:-1],
                        is_group_total = leaf_total,
                    ))
                    counter_ref[0] += 1
                    return
                lv   = remaining[0]
                rest = remaining[1:]
                if lv.get("type") == "custom_ref":
                    for choice in (custom_defs or {}).get(lv.get("ref", ""), []):
                        flt    = choice.get("filter", {})
                        c_mask = parent_mask & (_eval_filter(flt) if flt else pd.Series(True, index=df.index))
                        _recurse_ref(c_mask, rest, path + [choice["label"]])
                    return
                lq     = lv.get("question", "")
                lgrps  = lv.get("groups", [])
                show_t = lv.get("show_total", False)
                if show_t and lgrps:
                    _recurse_ref(parent_mask, rest, path + ["Total"], leaf_total=True)
                if not lgrps:
                    _recurse_ref(parent_mask, rest, path + [lv.get("label") or lq])
                else:
                    for g in lgrps:
                        g_mask = parent_mask & _make_mask(lq, g.get("value"), g.get("values"))
                        _recurse_ref(g_mask, rest, path + [g["label"]])

            for choice in ref_choices:
                flt    = choice.get("filter", {})
                c_mask = _eval_filter(flt) if flt else pd.Series(True, index=df.index)
                _recurse_ref(c_mask, levels, [choice["label"]])
            columns.extend(result_ref)
            continue

        # ── Total ──────────────────────────────────────────────────────────────
        # Detect Total: no "groups", no "question", no "cross" key.
        # Suppressed when any question-level entry uses show_total (each has its own Total).
        if "groups" not in entry and "question" not in entry and "cross" not in entry:
            if not _has_show_total:
                columns.append(BannerColumn(
                    group_label=group_label,
                    subgroup_label="Total",
                    letter="",
                    mask=pd.Series(True, index=df.index),
                    is_total=True,
                ))
            continue

        # ── N-way cross-tab (via "cross" key) ──────────────────────────────────
        # Format:
        #   { "label": "Q1 x Q2 x Q3", "cross": [
        #       { "question": "Q1", "values": [2, 3] },
        #       { "question": "Q2", "values": [2, 3, 4] },
        #       ...
        #   ]}
        # Generates the cartesian product of all dimensions.
        # level_labels = labels for dims[0..n-2]; subgroup_label = label for dim[-1].
        if "cross" in entry:
            dims = entry["cross"]
            dim_items: list[list[dict]] = []
            for dim in dims:
                q_ref = dim["question"]
                items = []
                for code in dim["values"]:
                    label = _code_label(q_ref, code)
                    mask  = _make_mask(q_ref, value=code, values=None)
                    items.append({"label": label, "mask": mask})
                dim_items.append(items)

            letter_idx  = 0
            prev_outer: str | None = None

            for combo in itertools.product(*dim_items):
                outer = combo[0]["label"]
                if outer != prev_outer:
                    letter_idx = 0
                    prev_outer = outer

                combined_mask = pd.Series(True, index=df.index)
                for item in combo:
                    combined_mask = combined_mask & item["mask"]

                columns.append(BannerColumn(
                    group_label=group_label,
                    subgroup_label=combo[-1]["label"],
                    letter=_letter(letter_idx),
                    mask=combined_mask,
                    is_total=False,
                    level_labels=[item["label"] for item in combo[:-1]],
                ))
                letter_idx += 1
            continue

        # ── Matrix rows as banner columns (via "use_matrix_rows") ────────────────
        # Format:
        #   { "label": "Brand", "question": "Q13_1", "use_matrix_rows": true }
        # Generates one BannerColumn per row in choices_i18n.rows.
        # Mask: respondents where Q13_1_r{code} is not NaN (have any response for that row).
        if entry.get("use_matrix_rows"):
            q_ref = entry["question"]
            meta  = _get_meta(q_ref)
            rows: dict = meta.get("choices_i18n", {}).get("rows", {})

            letter_idx = 0
            for row_code, label_raw in rows.items():
                row_label = (
                    label_raw.get("vi") or label_raw.get("en") or row_code
                    if isinstance(label_raw, dict) else str(label_raw)
                )
                col_name = _sub_col_for_row(meta, row_code, f"{_resolve(q_ref)}_r{row_code}")
                mask = (
                    df[col_name].notna() if col_name in df.columns
                    else pd.Series(False, index=df.index)
                )
                columns.append(BannerColumn(
                    group_label=group_label,
                    subgroup_label=row_label,
                    letter=_letter(letter_idx),
                    mask=mask,
                    is_total=False,
                ))
                letter_idx += 1
            continue

        # ── Multi-level / show_total banner (via "levels" or "show_total" key) ──────
        # Triggered when the entry declares:
        #   "levels": [...]   → multi-level nesting (Lv2, Lv3, …)
        #   "show_total": true → add a Total sub-column before the groups
        # Uses the recursive _expand_with_levels helper (mirrors JS buildBannerTree).
        if "levels" in entry or entry.get("show_total"):
            columns.extend(_expand_with_levels(entry, group_label))
            continue

        # ── Regular banner / manual cross-tab (via "groups" key) ───────────────
        # Supports:
        #   - Single-question banner:  entry has "question" + groups with value/values
        #   - Manual cross-tab:        groups have "conditions" + optional "subgroup"/"subgroup2"
        #   - Filtered Total:          exactly one group opts in with "is_total": true
        #     (e.g. per-brand appendix tables where "Total" itself must be scoped to
        #     that brand's respondents via a "conditions" filter — the bare-entry
        #     Total path above can't express a filter, it's always the full/
        #     unconditional dataset, so this is the only way to get a real is_total
        #     column when Total itself needs a condition)
        letter_idx  = 0
        prev_outer: str | None = None

        for grp in entry.get("groups", []):
            sub_mid = grp.get("subgroup2", "")   # outermost intermediate level
            mid_lbl = grp.get("subgroup",  "")   # inner intermediate level

            level_labels = [x for x in [sub_mid, mid_lbl] if x]
            outer = level_labels[0] if level_labels else None
            if outer and outer != prev_outer:
                letter_idx = 0
                prev_outer = outer

            # ── Build mask ──────────────────────────────────────────────────────
            if "conditions" in grp:
                mask = pd.Series(True, index=df.index)
                for cond in grp["conditions"]:
                    cq_ref = cond["question"]
                    mask   = mask & _make_mask(
                        cq_ref,
                        value=cond.get("value"),
                        values=cond.get("values"),
                    )
            else:
                q_ref = entry["question"]
                mask  = _make_mask(
                    q_ref,
                    value=grp.get("value"),
                    values=grp.get("values"),
                )

            columns.append(BannerColumn(
                group_label=group_label,
                subgroup_label=grp["label"],
                letter=_letter(letter_idx),
                mask=mask,
                is_total=bool(grp.get("is_total")),
                level_labels=level_labels,
            ))
            letter_idx += 1

    return columns


def nest_banner_with_matrix_rows(
    base_columns: list[BannerColumn],
    matrix_question: str,
    df: pd.DataFrame,
    q_pos_to_meta: dict | None = None,
    col_map: dict | None = None,
    groups: list[dict] | None = None,
) -> list[BannerColumn]:
    """Mở rộng mỗi cột banner gốc thành các sub-column — mỗi row matrix (hoặc group) 1 cột.

    Dùng cho ``banner_matrix`` của table item: row matrix (VD brand) thành cấp
    trong cùng của mọi cột banner. Mask mỗi sub-column = mask cột gốc ∩
    (respondent có giá trị không null ở cột row đó). Ký tự sig reset A, B, C…
    trong từng cột gốc. Cột sinh từ Total gốc có ``is_total=False``,
    ``from_total=True``.

    Parameters
    ----------
    base_columns : list[BannerColumn]
        Cột banner gốc (kết quả ``build_banner``).
    matrix_question : str
        Mã câu matrix dùng làm header (VD ``"Q17"``).
    df : pd.DataFrame
        rawdata.
    q_pos_to_meta : dict | None, optional
        Map mã câu hỏi → metadata. Không tìm thấy metadata của câu matrix →
        trả nguyên ``base_columns``. Mặc định None.
    col_map : dict | None, optional
        Map mã câu hỏi → tên cột df chính (dùng dựng tên cột fallback
        ``"{q}_r{code}"``). Mặc định None.
    groups : list[dict] | None, optional
        Danh sách group tường minh. Mỗi entry là dict gồm:
          - ``label``     : nhãn hiển thị trên header cột
          - ``row_code``  : 1 row code  (bật paired-matrix stub mode)
          - ``row_codes`` : list row code để hợp (mask = bất kỳ row nào không
                            null; paired-matrix stub mode bị tắt cho các cột này)
        Khi bỏ qua, mỗi row trong ``choices_i18n.rows`` thành 1 cột riêng
        (không có rows → trả nguyên ``base_columns``). Nhãn row ưu tiên ``vi``
        rồi ``en``.

    Returns
    -------
    list[BannerColumn]
        Các cột đã lồng.

    Header levels được sinh ra
    --------------------------
    - Cột Total   → group / brand                [level_labels=[]]
    - Cột khác    → group / sub-group / brand    [level_labels=[sub-group]]

    ``matrix_row_code`` chỉ được set cho cột 1 row; cột nhiều row (group) có
    ``matrix_row_code=None`` và quay về cách expand stub chuẩn.

    Raises
    ------
    KeyError
        Group trong ``groups`` thiếu ``label``.
    """

    def _resolve(q: str) -> str:
        """Đổi mã câu hỏi q sang tên cột df chính qua col_map (không có thì giữ nguyên)."""
        return col_map[q] if col_map and q in col_map else q

    q    = _resolve(matrix_question)
    meta = None
    if q_pos_to_meta:
        meta = q_pos_to_meta.get(matrix_question) or q_pos_to_meta.get(q)

    if not meta:
        return base_columns

    rows: dict = meta.get("choices_i18n", {}).get("rows", {})

    # ── Build brand_items as list of dicts ───────────────────────────────────
    # Each dict: { label, mask, row_code (single), row_codes (grouped) }
    brand_items: list[dict] = []

    if groups:
        for grp in groups:
            label = grp["label"]
            if "row_code" in grp:
                rc       = str(grp["row_code"])
                col_name = _sub_col_for_row(meta, rc, f"{q}_r{rc}")
                mask     = df[col_name].notna() if col_name in df.columns \
                           else pd.Series(False, index=df.index)
                brand_items.append({"label": label, "mask": mask,
                                    "row_code": rc, "row_codes": None})
            else:
                rcs  = [str(c) for c in grp.get("row_codes", [])]
                mask = pd.Series(False, index=df.index)
                for rc in rcs:
                    col_name = _sub_col_for_row(meta, rc, f"{q}_r{rc}")
                    if col_name in df.columns:
                        mask = mask | df[col_name].notna()
                brand_items.append({"label": label, "mask": mask,
                                    "row_code": None, "row_codes": rcs})
    else:
        if not rows:
            return base_columns
        for row_code, label_raw in rows.items():
            label    = label_raw.get("vi") or label_raw.get("en") or row_code \
                       if isinstance(label_raw, dict) else str(label_raw)
            col_name = _sub_col_for_row(meta, row_code, f"{q}_r{row_code}")
            mask     = df[col_name].notna() if col_name in df.columns \
                       else pd.Series(False, index=df.index)
            brand_items.append({"label": label, "mask": mask,
                                "row_code": row_code, "row_codes": None})

    # ── Nest each base column × brand_items ───────────────────────────────────
    result: list[BannerColumn] = []

    for col in base_columns:
        level_prefix: list[str] = [] if col.is_total \
                                   else list(col.level_labels) + [col.subgroup_label]
        letter_idx = 0
        for bi in brand_items:
            combined_mask = col.mask & bi["mask"]
            result.append(BannerColumn(
                group_label      = col.group_label,
                subgroup_label   = bi["label"],
                letter           = _letter(letter_idx),
                mask             = combined_mask,
                is_total         = False,
                level_labels     = level_prefix,
                matrix_row_code  = bi["row_code"],
                matrix_row_codes = bi["row_codes"],
                from_total       = col.is_total,
            ))
            letter_idx += 1

    return result
