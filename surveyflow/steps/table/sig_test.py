"""Kiểm định ý nghĩa thống kê (sig test) giữa các cột banner của data table.

Một engine duy nhất dùng chung cho mọi đường tính sig trong ``table_generator``
(SA dạng vector hoá, MA / ranking theo từng code, matrix paired mode, dòng
group/net, dòng mean). ``table_generator`` tạo 1 ``SampleFn`` (qua
``indicator_sampler`` / ``ma_union_sampler`` / ``value_sampler``) rồi gọi
``run_sig`` để nhận về chuỗi ký tự sig cho từng ô.

Tuỳ chọn theo từng sheet (``datatable.json`` → entry ``tables[]`` có ``show_sig``)
---------------------------------------------------------------------------
levels    : [90, 95]          chữ HOA = 95 %, chữ thường = 90 %
method    : "independent"     Welch t-test 2 mẫu độc lập (mặc định)
            "related"         paired t-test — chỉ hợp lệ cho cột brand của
                              matrix (``banner_matrix`` / horizontal matrix
                              paired mode); ở nơi khác bị từ chối
min_base  : 30                bỏ qua 1 cặp khi 1 trong 2 cột có ít hơn N
                              respondent trả lời câu hỏi
sig_pairs : [["A","B"], ...]  chỉ test các cặp ký tự này (mặc định: mọi cặp)
p_adjust  : null | "bonferroni" | "holm" | "fdr_bh"
            họ hiệu chỉnh = các cặp thực sự được test trên 1 dòng trong 1 nhóm sig
sig_total : "vs_rest"         Total vs X được test như (Total trừ X) vs X
                              (mặc định)
            "overlap"         các sub-column "Total" do show_total sinh ra được
                              test như 1 cột độc lập (hành vi trước 0.9; hai
                              mẫu chồng nhau nên đánh giá thấp khác biệt)
            "none"            cột show_total không được test
Cột Total chung (``is_total``) không bao giờ được test — nó không có ký tự.

n (và tỷ lệ 0/1) được tính trên các respondent ĐÃ TRẢ LỜI câu hỏi bên trong
cột, cùng base với phần trăm.

Bảng có trọng số (``"weight"`` trong datatable.json): mean/tỷ lệ được tính có
trọng số (m = Σwy / Σw) và phương sai dùng Taylor linearization,
Var(m) = n/(n-1) · Σ w²(y - m)² / (Σw)², với n = số respondent thật; t-test là
Welch với df Satterthwaite trên các phương sai đó. Khi mọi weight = 1 thì đúng
bằng Welch t-test không trọng số. ``min_base`` luôn đếm respondent thật
(n không trọng số).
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
    """Cấu hình sig test trong datatable.json không hợp lệ.

    Được raise bởi ``validate_sheet_sig`` và ``adjust_pvalues``; pipeline dừng và
    báo lỗi cho user (kế thừa ``ValueError``).
    """


@dataclass
class SigOptions:
    """Tuỳ chọn sig test đã chuẩn hoá cho 1 table item.

    Tạo bằng ``SigOptions.from_config`` từ dict cấu hình (gộp từ các sheet
    ``show_sig`` của ``tables[]`` + ``sig_direction`` cấp table), rồi truyền
    vào ``run_sig`` và ``describe``.

    Attributes
    ----------
    enabled : bool
        True = bật sig test; False → ``run_sig`` trả về chuỗi rỗng cho mọi ô.
        Mặc định False.
    levels : tuple
        Các mức tin cậy, tập con của (90, 95). Mặc định (90, 95).
    method : str
        ``"independent"`` (Welch, mặc định) hoặc ``"related"`` (paired t-test
        cho cột brand của matrix).
    min_base : int
        Số respondent thật tối thiểu mỗi cột để test 1 cặp. Mặc định
        ``DEFAULT_MIN_BASE`` (30).
    p_adjust : str | None
        ``None`` / ``"bonferroni"`` / ``"holm"`` / ``"fdr_bh"``. Mặc định None.
    sig_pairs : list | None
        Danh sách tuple (ký tự, ký tự) viết HOA được phép test; None = mọi cặp.
    sig_total : str
        ``"vs_rest"`` (mặc định) / ``"overlap"`` / ``"none"`` — cách test cột
        Total do ``show_total`` sinh ra.
    sig_direction : str
        ``"rows"`` (mặc định: so các cột trong cùng nhóm banner) hoặc
        ``"columns"`` (so các nhóm demographic trong cùng 1 brand — dùng cho
        horizontal matrix).
    col_letters : dict | None
        ``{banner_idx: letter}`` ghi đè ký tự cột (dùng ở chế độ
        ``"columns"``); None = dùng ``BannerColumn.letter``.
    """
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
        """Tạo ``SigOptions`` từ dict cấu hình (không validate).

        Thiếu key nào thì dùng mặc định của field đó; ``sig_pairs`` được chuyển
        thành list tuple chữ HOA, ``levels`` thành tuple. Việc kiểm tra tính
        hợp lệ do ``validate_sheet_sig`` làm trước đó.

        Parameters
        ----------
        cfg : dict | None
            Dict có thể chứa ``enabled``, ``levels``, ``method``, ``min_base``,
            ``p_adjust``, ``sig_pairs``, ``sig_total``, ``sig_direction``,
            ``col_letters``. None hoặc {} → mọi giá trị mặc định (tắt sig).

        Returns
        -------
        SigOptions
            Đối tượng tuỳ chọn đã chuẩn hoá.
        """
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
        """Ngưỡng alpha cho mức 95 % (0.05) — ký tự HOA; None nếu 95 không có trong ``levels``."""
        return 0.05 if 95 in self.levels else None

    @property
    def alpha_low(self) -> Optional[float]:
        """Ngưỡng alpha cho mức 90 % (0.10) — ký tự thường; None nếu 90 không có trong ``levels``."""
        return 0.10 if 90 in self.levels else None


def validate_sheet_sig(sheet: dict, *, paired_mode_available: bool, where: str = "") -> None:
    """Kiểm tra 1 định nghĩa sheet sig; raise SigConfigError nếu không hợp lệ.

    Được gọi khi đọc ``tables[]`` của từng table item, trước khi tính bảng.
    Không trả về gì khi hợp lệ.

    Parameters
    ----------
    sheet : dict
        Entry trong ``tables[]`` có ``show_sig``; đọc ``levels`` (mặc định
        [90, 95]), ``method`` (mặc định "independent"), ``min_base`` (mặc định
        30), ``p_adjust``, ``sig_total`` (mặc định "vs_rest"), ``sig_pairs``.
    paired_mode_available : bool
        True khi table dùng ``banner_matrix`` hoặc
        ``matrix_orientation: "horizontal"`` — các layout duy nhất mà cùng
        respondent xuất hiện ở 2 cột với dữ liệu khác nhau (mỗi cột 1 brand),
        đúng điều kiện paired test cần. Keyword-only.
    where : str, optional
        Tiền tố ngữ cảnh cho thông báo lỗi (VD tên table/sheet). Mặc định "".

    Raises
    ------
    SigConfigError
        ``levels`` không phải list con khác rỗng của [90, 95]; ``method`` không
        hợp lệ, hoặc ``"related"`` khi ``paired_mode_available`` là False;
        ``min_base`` không phải int >= 2 (bool bị từ chối); ``p_adjust`` /
        ``sig_total`` ngoài tập cho phép; ``sig_pairs`` không phải list các cặp
        2 chữ cái HOA khác nhau.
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
    """Tạo dòng chú thích sig test (1 dòng) ghi dưới tiêu đề sheet.

    Liệt kê mức tin cậy, phương pháp, min base, và (nếu có) p_adjust,
    sig_pairs, cách test cột Total.

    Parameters
    ----------
    opts : SigOptions
        Tuỳ chọn sig của table.
    paired_mode : bool, optional
        Keyword-only, mặc định False. Hiện không được dùng trong thân hàm —
        nội dung phương pháp chỉ phụ thuộc ``opts.method``.
    weight : str | None, optional
        Tên cột trọng số; có giá trị → thêm "(weighted by …, Taylor
        linearization)". Mặc định None (bảng không trọng số).

    Returns
    -------
    str
        Chuỗi chú thích, các phần ngăn bởi "    |    ".
    """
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
    """Welch t-test (không trọng số) vector hoá trên K cột cùng lúc.

    Dùng df Welch–Satterthwaite; được ``run_sig`` gọi khi method độc lập và
    bảng không có trọng số.

    Parameters
    ----------
    a1 : np.ndarray, shape (n1, K)
        Giá trị (0/1 hoặc số) của cột banner 1, mỗi dòng 1 respondent.
    a2 : np.ndarray, shape (n2, K)
        Giá trị của cột banner 2.

    Returns
    -------
    tuple[np.ndarray, np.ndarray]
        (t, p) cho từng cột K; p là NaN (và t = 0) ở cột có standard error = 0.
    """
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
    """Mean có trọng số và phương sai Taylor linearization của mean, theo từng cột.

    m = Σwy / Σw ; Var(m) = n/(n-1) · Σ w²(y - m)² / (Σw)².

    Parameters
    ----------
    a : np.ndarray, shape (n, K)
        Giá trị của n respondent trên K dòng thống kê.
    w : np.ndarray, shape (n,)
        Trọng số của từng respondent.

    Returns
    -------
    tuple[np.ndarray, np.ndarray]
        (m, v) — mean và phương sai của mean, mỗi mảng shape (K,).
    """
    n = a.shape[0]
    sw = w.sum()
    m = (w[:, None] * a).sum(0) / sw
    v = n / (n - 1) * ((w[:, None] ** 2) * (a - m) ** 2).sum(0) / sw ** 2
    return m, v


def welch_weighted(a1: np.ndarray, w1: np.ndarray,
                   a2: np.ndarray, w2: np.ndarray) -> "tuple[np.ndarray, np.ndarray]":
    """Welch t-test trên mean có trọng số (phương sai Taylor, df Satterthwaite).

    Được ``run_sig`` gọi khi method độc lập và bảng có trọng số. Với mọi
    weight = 1 cho kết quả giống ``welch``.

    Parameters
    ----------
    a1 : np.ndarray, shape (n1, K)
        Giá trị của cột banner 1.
    w1 : np.ndarray, shape (n1,)
        Trọng số respondent của cột 1.
    a2 : np.ndarray, shape (n2, K)
        Giá trị của cột banner 2.
    w2 : np.ndarray, shape (n2,)
        Trọng số respondent của cột 2.

    Returns
    -------
    tuple[np.ndarray, np.ndarray]
        (t, p) cho từng cột K; p là NaN ở cột có standard error = 0.
    """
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
    """Paired t-test trên hiệu mean có trọng số (phương sai Taylor, df n-1).

    Được ``run_sig`` gọi ở paired mode (method ``"related"``) khi bảng có
    trọng số; dòng của a1/a2/w là cùng 1 respondent theo cùng thứ tự.

    Parameters
    ----------
    a1 : np.ndarray, shape (n, K)
        Giá trị của brand/cột 1 cho n respondent chung.
    a2 : np.ndarray, shape (n, K)
        Giá trị của brand/cột 2 cho cùng n respondent.
    w : np.ndarray, shape (n,)
        Trọng số của các respondent đó.

    Returns
    -------
    tuple[np.ndarray, np.ndarray]
        (t, p) cho từng cột K; p là NaN ở cột có standard error = 0.
    """
    n = a1.shape[0]
    m, v = _taylor_mean_var(a1 - a2, w)
    se = np.sqrt(v)
    valid = se > 0
    t = np.where(valid, m / np.where(valid, se, 1.0), 0.0)
    p = np.where(valid, 2.0 * _scipy_stats.t.sf(np.abs(t), df=n - 1), np.nan)
    return t, p


def paired(a1: np.ndarray, a2: np.ndarray) -> "tuple[np.ndarray, np.ndarray]":
    """Paired t-test (không trọng số) vector hoá; dòng của a1/a2 là cùng respondent.

    Được ``run_sig`` gọi ở paired mode khi bảng không có trọng số. df = n-1.

    Parameters
    ----------
    a1 : np.ndarray, shape (n, K)
        Giá trị của brand/cột 1.
    a2 : np.ndarray, shape (n, K)
        Giá trị của brand/cột 2, cùng thứ tự respondent với a1.

    Returns
    -------
    tuple[np.ndarray, np.ndarray]
        (t, p) cho từng cột K; p là NaN ở cột có standard error = 0.
    """
    n = a1.shape[0]
    d = a1 - a2
    se = d.std(0, ddof=1) / np.sqrt(n)
    valid = se > 0
    t = np.where(valid, d.mean(0) / np.where(valid, se, 1.0), 0.0)
    p = np.where(valid, 2.0 * _scipy_stats.t.sf(np.abs(t), df=n - 1), np.nan)
    return t, p


def adjust_pvalues(p: np.ndarray, method: Optional[str]) -> np.ndarray:
    """Hiệu chỉnh p-value cho so sánh bội (kết quả giống ``multipletests`` của
    statsmodels với bonferroni / holm / fdr_bh).

    ``run_sig`` gọi cho từng dòng k của từng nhóm sig, với họ = các cặp thực sự
    được test trên dòng đó.

    Parameters
    ----------
    p : np.ndarray
        Mảng p-value thô (1 chiều).
    method : str | None
        ``None`` (không hiệu chỉnh), ``"bonferroni"``, ``"holm"`` hoặc
        ``"fdr_bh"``. Khi None hoặc chỉ có ≤ 1 p-value → trả về bản sao.

    Returns
    -------
    np.ndarray
        p-value đã hiệu chỉnh, cùng thứ tự với ``p``, chặn trên tại 1.0.

    Raises
    ------
    SigConfigError
        ``method`` không thuộc các giá trị trên (khi có > 1 p-value).
    """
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
    """Trả về khoá nhóm sig của 1 cột banner — chỉ các cột cùng khoá mới được so với nhau.

    Parameters
    ----------
    bc : BannerColumn
        Cột banner cần xếp nhóm.
    opts : SigOptions
        Dùng ``opts.sig_direction``: ``"rows"`` → khoá = ``group_label`` +
        ``level_labels`` (so các cột trong cùng nhóm banner); ``"columns"`` →
        khoá = matrix row code (hoặc các row code ghép, hoặc
        ``subgroup_label``) để so các nhóm demographic trong cùng 1 brand.

    Returns
    -------
    str | None
        Khoá nhóm; None (ở chế độ ``"columns"``) cho cột sinh từ Total
        (``from_total``) → cột đó không được test.
    """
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
    """So sánh từng cặp cột banner trong mỗi nhóm sig và sinh ký tự sig.

    Engine chính, được ``table_generator`` gọi cho mỗi block (SA, MA, group,
    mean, matrix...). Bỏ qua cột Total chung (``is_total``), cột show_total khi
    ``sig_total == "none"``, cột không ``eligible`` và cột không có khoá nhóm.
    Với ``sig_total == "vs_rest"`` (không paired), cặp (Total nhóm, X) được test
    như (Total trừ X) vs X — mẫu "phần còn lại" không được cache. Cặp bị bỏ khi
    không có trong ``sig_pairs`` hoặc dưới ``min_base`` (paired: số respondent
    chung < min_base). p-value được hiệu chỉnh theo ``p_adjust`` trên từng dòng
    trong từng nhóm. Cột có giá trị cao hơn nhận ký tự của cột kia: HOA nếu
    p < 0.05 (mức 95), thường nếu p < 0.10 (mức 90). RuntimeWarning của numpy
    bị tắt trong lúc tính.

    Parameters
    ----------
    banner_cols : list[BannerColumn]
        Danh sách cột banner của table (thứ tự = banner_idx).
    opts : SigOptions
        Tuỳ chọn sig; ``opts.enabled`` False → trả về chuỗi rỗng cho mọi ô.
    sample_fn : SampleFn
        ``sample_fn(col_index, mask) -> (index, values[n, K], weights[n] | None)``
        trả về mẫu respondent đã trả lời trong mask (xem các ``*_sampler``).
    n_rows : int
        Số dòng thống kê K mà sample_fn trả về (VD số code); 0 → trả về list rỗng.
    eligible : Callable[[int], bool] | None, optional
        Keyword-only. Hàm lọc banner_idx được phép test; None (mặc định) = mọi cột.
    paired_test : bool, optional
        Keyword-only. True → dùng paired t-test trên respondent chung của 2 cột
        (method "related" ở paired mode); False (mặc định) → Welch.

    Returns
    -------
    list[dict[int, str]]
        Mỗi dòng k (0..n_rows-1) 1 dict ``{banner_idx: marks}``; marks là chuỗi
        ký tự đã sort theo chữ cái (không phân biệt hoa/thường), "" nếu không sig.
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
        """Gọi sample_fn cho cột i với mask; cache theo i khi cache_it=True (mask gốc của cột)."""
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
    """Mask True ở respondent có giá trị cho cột câu hỏi (không NaN, không chuỗi rỗng).

    Parameters
    ----------
    series : pd.Series
        Cột rawdata của câu hỏi.

    Returns
    -------
    pd.Series
        Mask boolean cùng index.
    """
    return series.notna() & (series.astype(str).str.strip() != "")


def frame_sampler(frame: pd.DataFrame, weights: Optional[pd.Series] = None) -> SampleFn:
    """Tạo SampleFn từ 1 bảng giá trị đã tính sẵn (mỗi cột = 1 dòng cần test).

    Dùng khi giá trị 0/1 của từng dòng không đọc thẳng được từ 1 cột rawdata —
    VD câu ranking "Overall" (code xuất hiện ở bất kỳ vị trí nào) hay câu
    Matrix_MA ở paired mode (mỗi code là 1 cột nhị phân riêng của từng brand).
    Respondent có NaN ở dòng của *frame* = không trả lời câu → không vào base.

    Parameters
    ----------
    frame : pd.DataFrame
        Index trùng index data của table; K cột số (thường 0/1), NaN cho người
        không trả lời câu.
    weights : pd.Series | None, mặc định None
        Trọng số respondent; None = không trọng số.

    Returns
    -------
    SampleFn
        Hàm ``fn(i, mask) -> (index, values[n, K], weights | None)``.
    """
    vals = frame.apply(pd.to_numeric, errors="coerce")
    ok = vals.notna().all(axis=1)

    def fn(_i: int, mask: pd.Series):
        """Mẫu của các respondent trong *mask* có trả lời câu."""
        sel = mask & ok
        return sel[sel].index.to_numpy(), vals[sel].to_numpy(dtype=float), _w_of(weights, sel)
    return fn


def _w_of(weights: Optional[pd.Series], sel: pd.Series) -> Optional[np.ndarray]:
    """Lấy mảng trọng số float của các respondent được chọn.

    Parameters
    ----------
    weights : pd.Series | None
        Trọng số respondent; None = bảng không trọng số.
    sel : pd.Series
        Mask boolean các respondent được chọn.

    Returns
    -------
    np.ndarray | None
        Trọng số của respondent trong ``sel``; None nếu ``weights`` là None.
    """
    return None if weights is None else weights[sel].to_numpy(dtype=float)


def indicator_sampler(col: pd.Series, code_sets: "list[set[float]]",
                      weights: Optional[pd.Series] = None) -> SampleFn:
    """Tạo SampleFn cho mẫu 0/1: dòng k = 1 khi câu trả lời thuộc code_sets[k].

    Dùng cho sig của câu SA (từng code và group/net). Respondent không trả lời
    bị loại (base = người trả lời).

    Parameters
    ----------
    col : pd.Series
        Cột rawdata của câu hỏi (giá trị được ép sang số, lỗi → NaN).
    code_sets : list[set[float]]
        Mỗi phần tử là tập code của 1 dòng thống kê K (1 code hoặc 1 group).
    weights : pd.Series | None, optional
        Trọng số respondent; None (mặc định) = bảng không trọng số.

    Returns
    -------
    SampleFn
        Hàm ``fn(i, mask) -> (index, values[n, K], weights | None)``.
    """
    num = pd.to_numeric(col, errors="coerce")
    ok = answered(col)
    targets = [np.array(sorted(s), dtype=float) for s in code_sets]

    def fn(_i: int, mask: pd.Series):
        """Trả về (index, mảng 0/1 shape (n, K), trọng số) của người trả lời trong mask; _i bị bỏ qua."""
        sel = mask & ok
        vals = num[sel].to_numpy(dtype=float)
        arr = np.column_stack([np.isin(vals, t) for t in targets]).astype(float) \
            if targets else np.empty((len(vals), 0))
        return sel[sel].index.to_numpy(), arr, _w_of(weights, sel)
    return fn


def ma_union_sampler(frame: pd.DataFrame, sel_cols: list,
                     weights: Optional[pd.Series] = None) -> SampleFn:
    """Tạo SampleFn cho mẫu 0/1 của 1 dòng net MA: 1 = bất kỳ cột trong *sel_cols* == 1.

    Đếm theo người (không cộng count từng code), nên % net không vượt base.
    Đã trả lời = có ít nhất 1 cột của câu hỏi (toàn bộ *frame*) không NaN.

    Parameters
    ----------
    frame : pd.DataFrame
        Mọi cột binary của câu MA.
    sel_cols : list
        Các cột (code) thuộc nhóm net.
    weights : pd.Series | None, optional
        Trọng số respondent; None (mặc định) = bảng không trọng số.

    Returns
    -------
    SampleFn
        Hàm ``fn(i, mask) -> (index, values[n, 1], weights | None)``.
    """
    num = frame.apply(pd.to_numeric, errors="coerce")
    ok = num.notna().any(axis=1)
    hit = (num[sel_cols] == 1).any(axis=1).astype(float)

    def fn(_i: int, mask: pd.Series):
        """Trả về (index, mảng 0/1 shape (n, 1), trọng số) của người trả lời trong mask; _i bị bỏ qua."""
        sel = mask & ok
        return sel[sel].index.to_numpy(), hit[sel].to_numpy()[:, None], _w_of(weights, sel)
    return fn


def value_sampler(values: pd.Series, weights: Optional[pd.Series] = None) -> SampleFn:
    """Tạo SampleFn cho mẫu số (1 dòng) dùng cho sig của dòng Mean; giá trị NaN bị loại.

    Parameters
    ----------
    values : pd.Series
        Giá trị số của từng respondent (VD factor đã map, hoặc giá trị NUM).
    weights : pd.Series | None, optional
        Trọng số respondent; None (mặc định) = bảng không trọng số.

    Returns
    -------
    SampleFn
        Hàm ``fn(i, mask) -> (index, values[n, 1], weights | None)``.
    """
    ok = values.notna()

    def fn(_i: int, mask: pd.Series):
        """Trả về (index, mảng giá trị shape (n, 1), trọng số) của respondent có giá trị trong mask; _i bị bỏ qua."""
        sel = mask & ok
        return (sel[sel].index.to_numpy(), values[sel].to_numpy(dtype=float)[:, None],
                _w_of(weights, sel))
    return fn
