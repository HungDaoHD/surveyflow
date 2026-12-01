"""TableStep: datatable.json + rawdata + metadata → datatable.xlsx (nhiều sheet).

Module bước "table" của pipeline. ``TableStep.compute()`` tính bảng chéo
(banner × stub) cho từng table item trong ``datatable.json`` (áp filter cấp
table, trọng số, sig test, banner_matrix, matrix_orientation, dataset stack...),
``TableStep.render_xlsx()`` ghi ``datatable.xlsx`` (mỗi table item × mỗi sheet
trong ``tables`` = 1 worksheet, kèm sheet "Content" mục lục có hyperlink), và
``TableStep.render_chart_data()`` xuất ``chart_data.json`` cho appendix PPTX.

Được ``surveyflow.pipeline.Pipeline`` gọi ở Step 2 (table step); module cũng
chứa các helper định dạng ô Excel, layout banner, cấu hình sig test và gắn
trọng số (weights.csv).
"""
from __future__ import annotations

import logging
import time
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from surveyflow.core.base import Step
from surveyflow.steps.table.banner_builder import BannerColumn, build_banner, nest_banner_with_matrix_rows, _letter, eval_filter
from surveyflow.steps.table.table_generator import (
    StubBlock, StubRow, RowGroupBlock, RankingBlock, WEIGHT_COL, compute_table,
)
from surveyflow.steps.table.sig_test import (
    DEFAULT_MIN_BASE, DEFAULT_SIG_TOTAL, SigOptions, describe as sig_describe, validate_sheet_sig,
)

logger = logging.getLogger(__name__)

# ── Fills ──────────────────────────────────────────────────────────────────────
_F_GROUP   = PatternFill("solid", fgColor="1F4E79")   # navy  — group row
_F_MID     = PatternFill("solid", fgColor="2E75B6")   # blue  — mid / sub_mid rows
_F_DETAIL  = PatternFill("solid", fgColor="BDD7EE")   # light blue — detail row
_F_STAT    = PatternFill("solid", fgColor="EBF3FB")   # very light blue — stat rows
_F_SIG_HDR   = PatternFill("solid", fgColor="E2EFDA")   # light green — sig col header
_F_GROUP_ROW = PatternFill("solid", fgColor="BDD7EE")   # same as detail — stub group summary

# ── Fonts ──────────────────────────────────────────────────────────────────────
_WHITE_BOLD = Font(color="FFFFFF", bold=True, size=10)
_BOLD       = Font(bold=True, size=10)
_DARK_BOLD  = Font(color="1F4E79", bold=True, size=10)
_RED        = Font(color="FF0000", size=10)
_NORMAL     = Font(size=10)
_GREY       = Font(color="595959", size=9)

# ── Alignments ─────────────────────────────────────────────────────────────────
_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
_L = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_R = Alignment(horizontal="right",  vertical="center")

# ── Borders (black) ────────────────────────────────────────────────────────────
_S_THIN  = Side(style="thin",   color="000000")
_S_MED   = Side(style="medium", color="000000")
_S_THICK = Side(style="thick",  color="000000")

def _brd(thick_left: bool = False, thick_bottom: bool = False) -> Border:
    """Tạo border ô (màu đen), tuỳ chọn viền trái dày và viền dưới đậm.

    Dùng trong ``_write_sheet`` cho mọi ô header/data.

    Parameters
    ----------
    thick_left : bool
        True → viền trái ``thick`` (phân cách giữa các nhóm banner). Mặc định False (thin).
    thick_bottom : bool
        True → viền dưới ``medium`` (phân cách section/cuối block câu hỏi). Mặc định False (thin).

    Returns
    -------
    Border
        Border openpyxl; viền phải và trên luôn thin.
    """
    return Border(
        left   = _S_THICK if thick_left   else _S_THIN,
        right  = _S_THIN,
        top    = _S_THIN,
        bottom = _S_MED   if thick_bottom else _S_THIN,
    )

_BORDER = _brd()   # plain thin border (backwards-compat alias)

_STAT_TYPES = {"mean", "std", "se", "nps", "base_weighted",
               "min", "max", "median", "q1", "q3"}
# rows whose cells always show the computed value, also on a Count sheet
_VALUE_ONLY_TYPES = ("mean", "std", "se", "nps", "min", "max", "median", "q1", "q3")

# ── Cell helpers ───────────────────────────────────────────────────────────────

_FORMULA_TRIGGER = ("=", "+", "-", "@", "\t", "\r")

def _safe_str(v: Any) -> str:
    """Chống Excel formula injection: chuyển giá trị thành chuỗi và thêm 1 dấu
    cách phía trước nếu chuỗi bắt đầu bằng ký tự Excel hiểu là công thức
    (``=``, ``+``, ``-``, ``@``, tab, ``\\r``).

    Dùng cho mọi text lấy từ config/metadata trước khi ghi vào ô (title,
    label câu hỏi, label banner...).

    Parameters
    ----------
    v : Any
        Giá trị cần ghi; None → ``""``.

    Returns
    -------
    str
        Chuỗi an toàn để ghi vào ô.
    """
    s = str(v) if v is not None else ""
    if s and s[0] in _FORMULA_TRIGGER:
        return " " + s
    return s


_MAX_SHEET_NAME = 31  # Excel's hard limit


def _safe_sheet_name(sub_title: str, base_name: str, used: set[str]) -> str:
    """Tạo tên worksheet vừa giới hạn 31 ký tự của Excel và không trùng trong workbook.

    openpyxl chỉ *cảnh báo* ("Title is more than 31 characters …") khi nhận
    title dài hơn — không cắt ngắn cũng không raise, nên tên quá dài được ghi
    nguyên văn và file .xlsx có thể không mở sạch được trong Excel thật.
    ``sub_title`` là text tự do (VD "Appendix - Brand A") nên dễ đẩy
    ``"{sub_title} - {base_name}"`` vượt 31 ký tự → cắt ngắn ở đây: giữ nguyên
    ``base_name`` ngắn/có nghĩa ("Count"/"Pct"/"Sig"), rút ngắn ``sub_title``,
    rồi thêm hậu tố số ``" (2)"``, ``" (3)"``... khi trùng để 2 tên bị cắt
    không bao giờ âm thầm ghi đè sheet của nhau. Được ``render_xlsx`` gọi cho
    mỗi sheet.

    Parameters
    ----------
    sub_title : str
        ``sub_title`` của table item; rỗng → tên chỉ là ``base_name``.
    base_name : str
        Tên sheet trong ``tables[]`` (field ``"sheet"``, VD ``"Pct"``).
    used : set[str]
        Tập tên sheet đã dùng trong workbook; tên trả về được THÊM vào tập này (sửa tại chỗ).

    Returns
    -------
    str
        Tên sheet hợp lệ (≤ 31 ký tự), duy nhất.

    Raises
    ------
    ValueError
        Khi không tạo được tên duy nhất sau 998 hậu tố.
    """
    full = f"{sub_title} - {base_name}" if sub_title else base_name
    if len(full) <= _MAX_SHEET_NAME:
        name = full
    elif sub_title:
        suffix = f" - {base_name}"
        budget = _MAX_SHEET_NAME - len(suffix)
        name = (sub_title[:budget].rstrip() + suffix) if budget > 0 else full[:_MAX_SHEET_NAME]
    else:
        name = full[:_MAX_SHEET_NAME]

    if name not in used:
        used.add(name)
        return name

    for n in range(2, 1000):
        tag = f" ({n})"
        candidate = name[: _MAX_SHEET_NAME - len(tag)].rstrip() + tag
        if candidate not in used:
            used.add(candidate)
            return candidate
    raise ValueError(f"Could not generate a unique <=31-char sheet name for {full!r}")


def _set(ws, row, col, val=None, *, font=None, fill=None, align=None,
         border=None, num_fmt=None):
    """Ghi giá trị và style vào 1 ô; chỉ set những thuộc tính được truyền (khác None/rỗng).

    Helper dùng khắp ``_write_sheet``/``_write_content_sheet``.

    Parameters
    ----------
    ws : Worksheet
        Worksheet openpyxl.
    row : int
        Số dòng (bắt đầu từ 1).
    col : int
        Số cột (bắt đầu từ 1).
    val : Any
        Giá trị ô; None = giữ nguyên giá trị hiện có (chỉ đổi style). Mặc định None.
    font : Font | None
        Font openpyxl. Mặc định None (không đổi).
    fill : PatternFill | None
        Màu nền. Mặc định None.
    align : Alignment | None
        Căn lề. Mặc định None.
    border : Border | None
        Viền ô. Mặc định None.
    num_fmt : str | None
        Number format Excel (VD ``"0%"``, ``"0.00"``). Mặc định None.

    Returns
    -------
    None
    """
    cell = ws.cell(row=row, column=col)
    if val is not None:
        cell.value = val
    if font:    cell.font          = font
    if fill:    cell.fill          = fill
    if align:   cell.alignment     = align
    if border:  cell.border        = border
    if num_fmt: cell.number_format = num_fmt


def _merge(ws, r1, c1, r2, c2):
    """Merge vùng ô (r1, c1)→(r2, c2); bỏ qua nếu vùng chỉ có 1 ô.

    Parameters
    ----------
    ws : Worksheet
        Worksheet openpyxl.
    r1 : int
        Dòng đầu.
    c1 : int
        Cột đầu.
    r2 : int
        Dòng cuối.
    c2 : int
        Cột cuối.

    Returns
    -------
    None
    """
    if r1 == r2 and c1 == c2:
        return
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)


# ── Banner column layout ───────────────────────────────────────────────────────

def _banner_layout(banner_cols: list[BannerColumn], show_sig: bool) -> list[dict]:
    """Trả về danh sách phẳng các "slot" cột, mỗi slot ứng với 1 cột data Excel.

    Mỗi banner column sinh 1 slot ``"data"``; nếu ``show_sig`` thì thêm ngay
    sau nó 1 slot ``"sig"`` (cột hẹp chứa ký tự sig). Được ``_write_sheet`` gọi.

    Các field của mỗi slot:

    - ``kind`` : ``"data"`` | ``"sig"``
    - ``banner`` : BannerColumn
    - ``bc_index`` : int — vị trí trong ``banner_cols``, dùng để index các dict
      ``values``/``counts``/``sig_marks`` của StubRow
    - ``first_in_group`` : bool — True ở cột đầu tiên của mỗi nhóm banner mới
      → vẽ viền trái dày để tách các nhóm (slot ``"sig"`` luôn False)

    Parameters
    ----------
    banner_cols : list[BannerColumn]
        Các cột banner của table (đã build/nest).
    show_sig : bool
        True nếu sheet bật sig test (``show_sig`` trong ``tables[]``).

    Returns
    -------
    list[dict]
        Danh sách slot theo thứ tự cột.
    """
    slots: list[dict] = []
    prev_group: str | None = None
    for bc_idx, bc in enumerate(banner_cols):
        first = bc.group_label != prev_group
        prev_group = bc.group_label
        slots.append({
            "kind": "data", "banner": bc,
            "bc_index": bc_idx, "first_in_group": first,
        })
        if show_sig:
            slots.append({
                "kind": "sig", "banner": bc,
                "bc_index": bc_idx, "first_in_group": False,
            })
    return slots


# ── Sig-test config ──────────────────────────────────────────────────────────

_SIG_ROW_TYPES = ("percent", "group", "mean")
_SIG_SHEET_KEYS = ("levels", "method", "min_base", "sig_pairs", "p_adjust", "sig_total")


def _sheet_sig_options(sheet: dict) -> dict:
    """Lấy các key sig test của 1 sheet trong ``tables[]``, điền giá trị mặc định nếu thiếu.

    Mặc định: ``levels=[90, 95]``, ``method="independent"``,
    ``min_base=DEFAULT_MIN_BASE``, ``sig_pairs=None``, ``p_adjust=None``,
    ``sig_total=DEFAULT_SIG_TOTAL``. Dùng bởi ``_sig_config_from_tables`` (để
    tính sig) và ``_write_sheet`` (để in chú thích sig).

    Parameters
    ----------
    sheet : dict
        1 phần tử của mảng ``"tables"`` trong table item.

    Returns
    -------
    dict
        ``{"levels", "method", "min_base", "sig_pairs", "p_adjust", "sig_total"}``.
    """
    return {
        "levels":    sheet.get("levels", [90, 95]),
        "method":    sheet.get("method", "independent"),
        "min_base":  sheet.get("min_base", DEFAULT_MIN_BASE),
        "sig_pairs": sheet.get("sig_pairs"),
        "p_adjust":  sheet.get("p_adjust"),
        "sig_total": sheet.get("sig_total", DEFAULT_SIG_TOTAL),
    }


def _sig_config_from_tables(cfg: dict, tag: str = "") -> dict:
    """Dựng ``sig_config`` mà ``compute_table()`` dùng cho 1 table item.

    Ký tự sig được tính 1 lần cho mỗi table item, nên mọi sheet sig đang bật
    (``show_sig`` true và ``enabled`` khác False) của item phải thống nhất
    option: ``levels`` được gộp (union) như trước; các option khác lấy theo
    sheet sig đầu tiên, khác nhau thì log cảnh báo. Mỗi sheet được validate
    trước (``validate_sheet_sig``); ``method="related"`` chỉ hợp lệ khi table có
    ``banner_matrix`` hoặc ``matrix_orientation == "horizontal"``. Được
    ``TableStep.compute`` gọi.

    Parameters
    ----------
    cfg : dict
        1 table item trong datatable.json (đọc ``tables``, ``banner_matrix``,
        ``matrix_orientation``).
    tag : str
        Tiền tố dùng trong log/thông báo lỗi để chỉ rõ table (VD
        ``"[1/3] General"``). Mặc định ``""``.

    Returns
    -------
    dict
        Không có sheet sig nào → ``{"enabled": False, "levels": [90, 95],
        "method": "independent"}``; ngược lại ``{"enabled": True, "levels":
        [...] (đã sort), "method", "min_base", "sig_pairs", "p_adjust",
        "sig_total"}``.

    Raises
    ------
    SigConfigError
        Khi option sig của 1 sheet không hợp lệ (raise từ ``validate_sheet_sig``).
    """
    paired_ok = bool(cfg.get("banner_matrix")) or cfg.get("matrix_orientation") == "horizontal"
    sig_sheets = [t for t in cfg.get("tables", [])
                  if t.get("show_sig") and t.get("enabled", True)]
    if not sig_sheets:
        return {"enabled": False, "levels": [90, 95], "method": "independent"}

    levels: set = set()
    chosen: dict | None = None
    for t in sig_sheets:
        validate_sheet_sig(t, paired_mode_available=paired_ok,
                           where=f"{tag} sheet '{t.get('sheet', '?')}'")
        o = _sheet_sig_options(t)
        levels.update(o["levels"])
        o.pop("levels")
        if chosen is None:
            chosen = o
        elif o != chosen:
            logger.warning(
                "%s — sig sheets have different options %s vs %s; marks use the first sheet's",
                tag, chosen, o,
            )
    return {"enabled": True, "levels": sorted(levels), **chosen}


# ── Weighting ──────────────────────────────────────────────────────────────────

WEIGHTS_FILE = "weights.csv"
ID_COL = "task_id"


class WeightConfigError(ValueError):
    """Lỗi trọng số không hợp lệ hoặc bị thiếu cho field ``"weight"`` của 1 table.

    Raise bởi ``_attach_weight`` (VD không tìm thấy cột/weights.csv, trùng
    ``task_id``, weight thiếu/không phải số/âm, tổng weight = 0). Kế thừa
    ``ValueError``; pipeline dừng kèm vài ``task_id`` lỗi trong thông báo.
    """


def _attach_weight(df: pd.DataFrame, weight: str | None, data_dir: str | None,
                   tag: str = "", _cache: dict | None = None) -> pd.DataFrame:
    """Trả về ``df`` kèm trọng số của table trong cột ẩn ``WEIGHT_COL``.

    ``weight`` (datatable.json, cấp table) là tên cột trọng số. Đọc từ
    rawdata.csv nếu cột đó có trong ``df``, nếu không thì đọc từ
    ``<data_dir>/weights.csv`` và ghép theo ``task_id`` — file riêng nên trọng
    số không bị mất khi ingest lại (rawdata.csv được sinh lại từ data QMe).
    Mọi respondent của table phải có weight ≥ 0 (0 = không tính vào mọi số có
    trọng số nhưng vẫn được đếm ở "Unweighted base"). Được ``TableStep.compute``
    gọi cho mỗi table item, SAU khi áp filter cấp table (nên chỉ kiểm tra
    respondent của table đó).

    Parameters
    ----------
    df : pd.DataFrame
        Data respondent của table (đã lọc theo ``"filter"`` cấp table).
    weight : str | None
        Tên cột trọng số (field ``"weight"`` cấp table); None/rỗng = không
        trọng số → bỏ cột ``WEIGHT_COL`` nếu đã có và trả ``df``.
    data_dir : str | None
        Thư mục data chứa weights.csv; None → thư mục hiện tại ``"."``.
    tag : str
        Tiền tố cho log/thông báo lỗi (tên table). Mặc định ``""``.
    _cache : dict | None
        Cache ``{đường_dẫn_weights.csv: DataFrame}`` dùng chung giữa các table
        để chỉ đọc file 1 lần (``TableStep.compute`` truyền
        ``context["_weights_cache"]``). Mặc định None = không cache.

    Returns
    -------
    pd.DataFrame
        Bản sao ``df`` có thêm cột ``WEIGHT_COL`` (float).

    Raises
    ------
    WeightConfigError
        Khi cột không có trong rawdata.csv và weights.csv không tồn tại;
        weights.csv thiếu cột ``task_id``/cột weight; rawdata không có cột
        ``task_id``; ``task_id`` trùng trong weights.csv; có respondent weight
        thiếu/không phải số/âm; hoặc mọi weight đều bằng 0.
    """
    if not weight:
        return df.drop(columns=[WEIGHT_COL]) if WEIGHT_COL in df.columns else df
    pfx = f"{tag} — " if tag else ""

    if weight in df.columns:
        w = pd.to_numeric(df[weight], errors="coerce")
        source = "rawdata.csv"
    else:
        path = Path(data_dir or ".") / WEIGHTS_FILE
        cache = _cache if _cache is not None else {}
        if str(path) not in cache:
            if not path.exists():
                raise WeightConfigError(
                    f"{pfx}weight '{weight}': column not in rawdata.csv and {path} not found. "
                    f"Create {WEIGHTS_FILE} with columns '{ID_COL}' and '{weight}'.")
            cache[str(path)] = pd.read_csv(path, dtype={ID_COL: str}, encoding="utf-8-sig")
        wdf = cache[str(path)]
        if ID_COL not in wdf.columns or weight not in wdf.columns:
            raise WeightConfigError(
                f"{pfx}{path} must have columns '{ID_COL}' and '{weight}', "
                f"found {list(wdf.columns)}")
        if ID_COL not in df.columns:
            raise WeightConfigError(f"{pfx}rawdata.csv has no '{ID_COL}' column to join weights on")
        dup = wdf[ID_COL][wdf[ID_COL].duplicated()].unique()
        if len(dup):
            raise WeightConfigError(
                f"{pfx}{path}: duplicated {ID_COL} {list(dup[:10])}")
        lookup = pd.to_numeric(wdf.set_index(ID_COL)[weight], errors="coerce")
        w = df[ID_COL].astype(str).map(lookup)
        source = str(path)

    bad = w.isna() | (w < 0)
    if bad.any():
        ids = (df.loc[bad, ID_COL].astype(str).tolist()[:10]
               if ID_COL in df.columns else df.index[bad].tolist()[:10])
        raise WeightConfigError(
            f"{pfx}weight '{weight}' ({source}): {int(bad.sum())} respondent(s) of this "
            f"table have a missing, non-numeric or negative weight, e.g. {ID_COL} {ids}")
    if float(w.sum()) <= 0:
        raise WeightConfigError(f"{pfx}weight '{weight}': all weights are 0")
    logger.info("%sweighted by '%s' from %s (n=%d, sum of weights=%.2f)",
                pfx, weight, source, len(w), float(w.sum()))
    return df.assign(**{WEIGHT_COL: w.astype(float)})


# ── Sheet writer ───────────────────────────────────────────────────────────────

def _write_sheet(
    ws,
    config: dict,
    table_cfg: dict,
    banner_cols: list[BannerColumn],
    blocks: list[StubBlock | RowGroupBlock],
) -> "list[int]":
    """Ghi 1 worksheet của datatable.xlsx (1 table item × 1 sheet trong ``tables[]``).

    Bố cục: dòng 1 title, dòng 2 sub_title, dòng 3 "Cell content" (+ "Weighted
    by" nếu có trọng số), dòng 4 mô tả sig test (nếu bật), dòng 5 nhãn nhóm
    banner, các dòng level (banner nhiều cấp), dòng detail (subgroup label),
    dòng ký tự cột (chỉ khi bật sig), rồi tới các block câu hỏi. Mỗi block: 1
    dòng header (kiêm dòng Base / "Unweighted base") + các dòng data (percent/
    group/stat). Sheet ``"count"`` ghi count (đã weight, làm tròn) trừ các dòng
    stat tính toán (mean/std/se/nps/min/max/median/q1/q3) luôn ghi giá trị.
    RowGroupBlock và RankingBlock ``rank_dist`` có 1 dòng section navy rồi tới
    các sub-block; RankingBlock ``any_rank`` render sub-block duy nhất như block
    thường. Cuối cùng freeze pane tại ô data đầu tiên. Được ``render_xlsx`` gọi.

    Parameters
    ----------
    ws : Worksheet
        Worksheet openpyxl rỗng cần ghi.
    config : dict
        Table item trong datatable.json (đọc ``title``, ``sub_title``, ``weight``).
    table_cfg : dict
        1 phần tử ``tables[]``: ``cell_content`` (``"count"`` |
        ``"percentage"``, mặc định ``"percentage"``), ``show_sig`` (mặc định
        False), ``decimal`` (số chữ số thập phân của %, mặc định 0) và các key
        sig (``levels``, ``method``...) dùng cho dòng chú thích. Ký tự sig thì
        đã được tính 1 lần cho mỗi table item (xem ``_sig_config_from_tables``).
    banner_cols : list[BannerColumn]
        Các cột banner của table.
    blocks : list[StubBlock | RowGroupBlock]
        Các block kết quả từ ``compute_table`` (có thể gồm RankingBlock).

    Returns
    -------
    list[int]
        Dòng đầu tiên của mỗi block cấp cao nhất (cùng thứ tự với ``blocks``) —
        dùng cho hyperlink ở sheet Content.
    """
    cell_content = table_cfg.get("cell_content", "percentage")   # "count" | "percentage"
    show_sig     = table_cfg.get("show_sig", False)
    # sig legend comes from the sheet definition (the marks themselves were
    # computed once per table item — see _sig_config_from_tables)
    sig_opts = SigOptions.from_config({**_sheet_sig_options(table_cfg), "enabled": show_sig})
    weight_var = config.get("weight") or None

    _dec = table_cfg.get("decimal")
    pct_fmt = "0%" if _dec is None or _dec == 0 else ("0." + "0" * int(_dec) + "%")

    slots   = _banner_layout(banner_cols, show_sig)
    n_slots = len(slots)
    DATA_COL = 5   # col E is first data column

    # ── Column widths ────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 6    # code col
    ws.column_dimensions["D"].width = 30   # answer label col
    for i, slot in enumerate(slots):
        ltr = get_column_letter(DATA_COL + i)
        ws.column_dimensions[ltr].width = 6 if slot["kind"] == "sig" else 13

    # ── Row 1: title ─────────────────────────────────────────────────
    _merge(ws, 1, 1, 1, DATA_COL + n_slots - 1)
    _set(ws, 1, 1, _safe_str(config.get("title", "Data Table")),
         font=Font(bold=True, size=13, color="1F4E79"), align=_L)
    ws.row_dimensions[1].height = 22

    # ── Row 2: sub_title (or spacer) ─────────────────────────────────
    sub_title = config.get("sub_title", "")
    if sub_title:
        _merge(ws, 2, 1, 2, DATA_COL + n_slots - 1)
        _set(ws, 2, 1, _safe_str(sub_title),
             font=Font(bold=True, size=11, color="2E75B6"), align=_L)
        ws.row_dimensions[2].height = 18
    else:
        ws.row_dimensions[2].height = 5

    # ── Row 3: cell content info ─────────────────────────────────────
    _info = f"Cell content: {cell_content}"
    if weight_var:
        _info += f"    |    Weighted by: {weight_var}"
    _set(ws, 3, 1, _info, font=_NORMAL)
    ws.row_dimensions[3].height = 16

    # ── Row 4: sig test info (method + levels) ───────────────────────
    if show_sig:
        _set(ws, 4, 1, sig_describe(sig_opts, weight=weight_var), font=_NORMAL)
    ws.row_dimensions[4].height = 16

    # ── Row 5: banner GROUP labels ───────────────────────────────────
    group_spans: list[tuple[str, int, int, bool]] = []   # label, c1, c2, first
    for i, slot in enumerate(slots):
        col   = DATA_COL + i
        label = slot["banner"].group_label
        if group_spans and group_spans[-1][0] == label:
            group_spans[-1] = (label, group_spans[-1][1], col, group_spans[-1][3])
        else:
            first = len(group_spans) == 0   # no thick for first group's left edge
            group_spans.append((label, col, col, first))

    for idx, (label, c1, c2, _) in enumerate(group_spans):
        thick = idx > 0   # thick left border between groups (not on the very first)
        _merge(ws, 5, c1, 5, c2)
        _set(ws, 5, c1, _safe_str(label),
             font=_WHITE_BOLD, fill=_F_GROUP, align=_C, border=_brd(thick))
    ws.row_dimensions[5].height = 20

    # ── Dynamic row numbering ─────────────────────────────────────────────────
    # max_levels = max number of intermediate level rows across all banner columns.
    # 0 levels → plain:    group(5) / detail(6) / letter(7)
    # N levels → N-level:  group(5) / level0(6) / … / level(N-1)(5+N) / detail(6+N) / letter(7+N)
    max_levels = max((len(bc.level_labels) for bc in banner_cols), default=0)
    DETAIL_ROW = 6 + max_levels
    LETTER_ROW = DETAIL_ROW + 1
    DATA_START = (LETTER_ROW + 1) if show_sig else (DETAIL_ROW + 1)

    # ── Level rows (one per intermediate level) ────────────────────────────────
    # At level row i, columns that have a label at that depth show it merged across
    # all consecutive sibling slots (same group + same level prefix up to i).
    # Columns with fewer levels show an empty filled cell.
    # Fill: outermost level = navy (_F_GROUP), all inner levels = blue (_F_MID).
    for level_idx in range(max_levels):
        level_row = 6 + level_idx
        fill      = _F_GROUP if level_idx == 0 else _F_MID
        i = 0
        while i < len(slots):
            slot  = slots[i]
            bc    = slot["banner"]
            c1    = DATA_COL + i
            thick = slot["first_in_group"] and i > 0

            # Find end of merge run: same group + same level prefix up to level_idx
            j = i + 1
            while j < len(slots):
                other = slots[j]["banner"]
                if (other.group_label != bc.group_label or
                        other.level_labels[:level_idx + 1] != bc.level_labels[:level_idx + 1]):
                    break
                j += 1
            c2 = DATA_COL + j - 1

            if len(bc.level_labels) > level_idx:
                _merge(ws, level_row, c1, level_row, c2)
                _set(ws, level_row, c1, _safe_str(bc.level_labels[level_idx]),
                     font=_WHITE_BOLD, fill=fill, align=_C, border=_brd(thick))
            else:
                _merge(ws, level_row, c1, level_row, c2)
                _set(ws, level_row, c1, fill=fill, border=_brd(thick))
            i = j
        ws.row_dimensions[level_row].height = 18

    # ── Detail row: ALL columns show subgroup_label ───────────────────────
    detail_thick_bot = not show_sig
    i = 0
    while i < len(slots):
        slot  = slots[i]
        bc    = slot["banner"]
        c1    = DATA_COL + i
        j     = i
        while j < len(slots) and slots[j]["banner"] is bc:
            j += 1
        thick = slot["first_in_group"] and i > 0
        _merge(ws, DETAIL_ROW, c1, DETAIL_ROW, DATA_COL + j - 1)
        _set(ws, DETAIL_ROW, c1, _safe_str(bc.subgroup_label),
             font=_DARK_BOLD, fill=_F_DETAIL, align=_C,
             border=_brd(thick, thick_bottom=detail_thick_bot))
        i = j
    ws.row_dimensions[DETAIL_ROW].height = 18

    # ── Letter row ────────────────────────────────────────────────────────
    if show_sig:
        for i, slot in enumerate(slots):
            col   = DATA_COL + i
            thick = slot["first_in_group"] and i > 0
            if slot["kind"] == "data":
                _set(ws, LETTER_ROW, col, slot["banner"].letter,
                     font=_BOLD, fill=_F_DETAIL, align=_C,
                     border=_brd(thick, thick_bottom=True))
            else:
                _set(ws, LETTER_ROW, col, "Sig",
                     font=_GREY, fill=_F_STAT, align=_C,
                     border=_brd(False, thick_bottom=True))
        ws.row_dimensions[LETTER_ROW].height = 16
    else:
        ws.row_dimensions[LETTER_ROW].height = 0

    # ── Stub rows ────────────────────────────────────────────────────
    cur = DATA_START

    def _write_block(block: StubBlock, cur: int, is_sub: bool = False) -> int:
        """Ghi 1 StubBlock bắt đầu từ dòng ``cur``; trả về số dòng ``cur`` đã cập nhật.

        ``is_sub`` = True → header nhạt (sub-block của row_group/ranking); block không có row → không ghi gì.
        """
        if not block.rows:
            return cur

        base_row  = next((r for r in block.rows if r.row_type == "base"), None)
        data_rows = [r for r in block.rows if r.row_type != "base"]

        # Question header row (doubles as Base row)
        hdr_fill = _F_STAT if is_sub else _F_MID
        hdr_font = _BOLD if is_sub else _WHITE_BOLD
        _set(ws, cur, 1, _safe_str(block.question_code),
             font=hdr_font, fill=hdr_fill, align=_C, border=_brd(thick_bottom=True))
        _set(ws, cur, 2, _safe_str(f"{block.question_label} ({block.answer_type})"),
             font=hdr_font, fill=hdr_fill, align=_L, border=_brd(thick_bottom=True))
        _set(ws, cur, 3, "Code",
             font=hdr_font, fill=hdr_fill, align=_C, border=_brd(thick_bottom=True))
        _has_wbase = any(r.row_type == "base_weighted" for r in block.rows)
        _set(ws, cur, 4, ("Unweighted base" if _has_wbase else "Base") if base_row else "",
             font=hdr_font, fill=hdr_fill, align=_L, border=_brd(thick_bottom=True))

        for i, slot in enumerate(slots):
            col   = DATA_COL + i
            thick = slot["first_in_group"] and i > 0
            if slot["kind"] == "sig" or base_row is None:
                _set(ws, cur, col, fill=hdr_fill, border=_brd(thick, thick_bottom=True))
                continue
            bc_idx = slot["bc_index"]
            val    = int(base_row.counts.get(bc_idx, 0))
            _set(ws, cur, col, val,
                 font=hdr_font, fill=hdr_fill,
                 align=_R, border=_brd(thick, thick_bottom=True), num_fmt="0")

        ws.row_dimensions[cur].height = 17
        cur += 1

        # Data rows
        n_data = len(data_rows)
        for row_idx, stub_row in enumerate(data_rows):
            r           = cur
            is_stat     = stub_row.row_type in _STAT_TYPES
            is_group    = stub_row.row_type in ("group", "calc")
            is_last_row = row_idx == n_data - 1

            _row_fill = (
                _F_STAT if is_stat else
                None
            )
            _lbl_font = (
                _DARK_BOLD if is_stat  else
                _BOLD      if is_group else
                _NORMAL
            )

            _set(ws, r, 1, border=_brd(thick_bottom=is_last_row))
            _set(ws, r, 2, border=_brd(thick_bottom=is_last_row))

            _code_val = None
            if not is_stat and not is_group and stub_row.code is not None:
                try:
                    _code_val = int(stub_row.code)
                except (ValueError, TypeError):
                    _code_val = stub_row.code
            _set(ws, r, 3, _code_val,
                 font=_NORMAL, fill=_row_fill,
                 align=_C, border=_brd(thick_bottom=is_last_row))

            _set(ws, r, 4, _safe_str(stub_row.label),
                 font=_lbl_font, fill=_row_fill,
                 align=_L, border=_brd(thick_bottom=is_last_row))

            for i, slot in enumerate(slots):
                col    = DATA_COL + i
                bc_idx = slot["bc_index"]
                thick  = slot["first_in_group"] and i > 0

                if slot["kind"] == "sig":
                    if stub_row.row_type in _SIG_ROW_TYPES and show_sig:
                        mark = stub_row.sig_marks.get(bc_idx, "")
                        _set(ws, r, col, mark or None,
                             font=_RED if mark else _NORMAL,
                             align=_C, border=_brd(False, thick_bottom=is_last_row))
                    else:
                        _set(ws, r, col, border=_brd(False, thick_bottom=is_last_row))
                    continue

                _computed_stat = stub_row.row_type in _VALUE_ONLY_TYPES
                raw = (
                    stub_row.values.get(bc_idx)
                    if (cell_content != "count" or _computed_stat)
                    else stub_row.counts.get(bc_idx)
                )

                if stub_row.row_type == "base_weighted":
                    val = round(float(stub_row.values.get(bc_idx, 0.0)))
                    fmt = "0"
                    fnt = _DARK_BOLD
                elif cell_content == "count" and not _computed_stat:
                    val = int(round(float(raw))) if raw is not None else 0
                    fmt = "0"
                    fnt = _DARK_BOLD if is_stat else (_BOLD if is_group else _NORMAL)
                elif stub_row.row_type in ("percent", "group", "calc"):
                    val = float(raw) if raw is not None else 0.0
                    fmt = pct_fmt
                    fnt = _BOLD if is_group else _NORMAL
                else:
                    val = float(raw) if raw is not None else 0.0
                    fmt = "0.00"
                    fnt = _DARK_BOLD

                _set(ws, r, col, val,
                     font=fnt, fill=_row_fill, align=_R,
                     border=_brd(thick, thick_bottom=is_last_row),
                     num_fmt=fmt)

            ws.row_dimensions[r].height = 15
            cur += 1

        return cur

    block_rows: list[int] = []
    for block in blocks:
        block_rows.append(cur)

        if isinstance(block, RowGroupBlock):
            # ── Section header row (navy, full width) ────────────────
            last_col = DATA_COL + len(slots) - 1
            _merge(ws, cur, 1, cur, last_col)
            _set(ws, cur, 1, _safe_str(block.row_label),
                 font=_WHITE_BOLD, fill=_F_GROUP, align=_L,
                 border=_brd(thick_bottom=True))
            ws.row_dimensions[cur].height = 18
            cur += 1
            # Sub-blocks (one per question item) — rendered with subdued header
            for sub_block in block.sub_blocks:
                cur = _write_block(sub_block, cur, is_sub=True)

        elif isinstance(block, RankingBlock):
            if block.mode == "any_rank":
                # Flat MA-style — render the single sub_block as a normal block
                cur = _write_block(block.sub_blocks[0], cur, is_sub=False)
            else:
                # rank_dist — navy section header then one sub-block per rank position
                last_col = DATA_COL + len(slots) - 1
                _merge(ws, cur, 1, cur, last_col)
                _set(ws, cur, 1,
                     _safe_str(f"{block.question_code}  {block.question_label} (ranking)"),
                     font=_WHITE_BOLD, fill=_F_GROUP, align=_L,
                     border=_brd(thick_bottom=True))
                ws.row_dimensions[cur].height = 18
                cur += 1
                for sub_block in block.sub_blocks:
                    cur = _write_block(sub_block, cur, is_sub=True)

        else:
            cur = _write_block(block, cur, is_sub=False)

    # freeze panes
    ws.freeze_panes = ws.cell(row=DATA_START, column=DATA_COL)
    return block_rows


# ── Hide all-zero rows / columns (table-level options) ─────────────────────────

_HIDEABLE_ROW_TYPES = ("percent", "group")


def _drop_zero_rows(blocks: list) -> list:
    """Bỏ các dòng percent/group có count = 0 ở MỌI cột banner.

    Dùng khi table item có ``"hide_zero_rows": true`` (``TableStep.compute``
    gọi sau ``compute_table``). Dòng base, stat và công thức được giữ nguyên.
    Đệ quy vào sub_blocks của RowGroupBlock/RankingBlock.

    Parameters
    ----------
    blocks : list
        Các block (StubBlock/RowGroupBlock/RankingBlock); bị sửa tại chỗ.

    Returns
    -------
    list
        Chính ``blocks`` (đã lọc dòng).
    """
    def _clean(block):
        """Lọc dòng toàn-0 của ``block`` tại chỗ; với block nhóm thì đệ quy vào từng sub-block."""
        if isinstance(block, (RowGroupBlock, RankingBlock)):
            for sb in block.sub_blocks:
                _clean(sb)
            return
        block.rows = [
            r for r in block.rows
            if r.row_type not in _HIDEABLE_ROW_TYPES
            or any(float(v or 0) != 0 for v in r.counts.values())
        ]
    for b in blocks:
        _clean(b)
    return blocks


def _drop_empty_columns(banner_cols: list[BannerColumn], df: pd.DataFrame) -> list[BannerColumn]:
    """Bỏ các cột banner không có respondent nào.

    Dùng khi table item có ``"hide_zero_cols": true`` (``TableStep.compute`` gọi
    sau khi build banner). Cột Total chung (``is_total``) luôn được giữ; ký tự
    cột KHÔNG được đánh lại, nên ký tự sig và ``"sig_pairs"`` vẫn trỏ đúng các
    cột cũ.

    Parameters
    ----------
    banner_cols : list[BannerColumn]
        Các cột banner đã build.
    df : pd.DataFrame
        Data respondent của table (đã lọc filter cấp table); mask của từng cột
        được reindex theo ``df.index``.

    Returns
    -------
    list[BannerColumn]
        Các cột còn giữ lại (giữ thứ tự).
    """
    kept = [bc for bc in banner_cols
            if bc.is_total or bool(bc.mask.reindex(df.index, fill_value=False).any())]
    if len(kept) < len(banner_cols):
        logger.info("hide_zero_cols: %d empty banner column(s) hidden",
                    len(banner_cols) - len(kept))
    return kept


# ── Content sheet ──────────────────────────────────────────────────────────────

CONTENT_SHEET = "Content"


def _block_title(block) -> "tuple[str, str]":
    """Lấy (mã, nhãn) hiển thị của 1 block cho sheet Content.

    Parameters
    ----------
    block : StubBlock | RowGroupBlock | RankingBlock
        Block cấp cao nhất của 1 table.

    Returns
    -------
    tuple[str, str]
        RowGroupBlock → ``(row_code, row_label)``; block khác →
        ``(question_code, question_label)``.
    """
    if isinstance(block, RowGroupBlock):
        return block.row_code, block.row_label
    return block.question_code, block.question_label


def _write_content_sheet(ws, entries: list[dict]) -> None:
    """Ghi sheet "Content": mục lục mọi table item và câu hỏi, mỗi sheet 1 hyperlink tới dòng đầu của câu đó.

    Mỗi table item có 1 dòng tiêu đề (``sub_title`` → ``title`` → ``"Table"``)
    kèm link tới ô A1 của từng sheet; tiếp theo là 1 dòng / câu hỏi (STT, mã,
    nhãn, link tới dòng của câu trong từng sheet). Table item không có sheet
    nào bật thì bỏ qua. Được ``render_xlsx`` gọi sau khi ghi xong mọi sheet.

    Parameters
    ----------
    ws : Worksheet
        Worksheet "Content" (đã tạo ở đầu workbook).
    entries : list[dict]
        ``[{"cfg": table_item, "blocks": [...], "sheets": [(sheet_name,
        base_name, block_rows), ...]}]`` — ``block_rows`` là giá trị trả về
        của ``_write_sheet``.

    Returns
    -------
    None
    """
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 70
    _set(ws, 1, 1, "Content", font=Font(bold=True, size=13, color="1F4E79"), align=_L)
    r = 3
    link_font = Font(color="0563C1", underline="single")
    for e in entries:
        sheets = e["sheets"]
        if not sheets:
            continue
        cfg = e["cfg"]
        _set(ws, r, 1, _safe_str(cfg.get("sub_title") or cfg.get("title") or "Table"),
             font=_WHITE_BOLD, fill=_F_GROUP, align=_L)
        for j, (sheet_name, base_name, _) in enumerate(sheets):
            c = ws.cell(row=r, column=5 + j, value=base_name)
            c.hyperlink = f"#'{sheet_name}'!A1"
            c.font, c.fill, c.alignment = _WHITE_BOLD, _F_GROUP, _C
            ws.column_dimensions[get_column_letter(5 + j)].width = max(
                ws.column_dimensions[get_column_letter(5 + j)].width or 0, 10)
        r += 1
        for k, block in enumerate(e["blocks"]):
            code, label = _block_title(block)
            _set(ws, r, 1, k + 1, font=_NORMAL, align=_C)
            _set(ws, r, 3, _safe_str(code), font=_NORMAL, align=_L)
            _set(ws, r, 4, _safe_str(label), font=_NORMAL, align=_L)
            for j, (sheet_name, base_name, block_rows) in enumerate(sheets):
                if k >= len(block_rows):
                    continue
                c = ws.cell(row=r, column=5 + j, value=base_name)
                c.hyperlink = f"#'{sheet_name}'!A{block_rows[k]}"
                c.font, c.alignment = link_font, _C
            r += 1
        r += 1
    ws.freeze_panes = "A3"


# ── Helpers ────────────────────────────────────────────────────────────────────

def _build_lookup_maps(metadata: dict) -> tuple[dict[str, str], dict[str, dict]]:
    """Dựng ``col_map`` và ``q_pos_to_meta`` từ metadata.

    Cả 2 map đều có 2 key cho mỗi câu: ``"q{position}"`` và ``label`` của câu
    (nếu khác). Câu không có ``position`` bị bỏ qua. Được ``TableStep.compute``
    gọi 1 lần cho data gốc và 1 lần cho mỗi dataset stack được dùng.

    ``col_map`` map tham chiếu câu hỏi → tên cột thật trong df:

    - SA / ranking / MA kiểu cũ (phân cách dấu chấm phẩy): ``rawdata_columns[0]``
      (cột df thật).
    - MA binary (``len(rawdata_columns) > 1``): giữ nguyên label; nơi gọi đọc
      trực tiếp ``q_meta["rawdata_columns"]`` và định tuyến từng choice tới đúng cột.

    Parameters
    ----------
    metadata : dict
        Nội dung metadata.json (đọc ``metadata["questions"]``: ``position``,
        ``label``, ``answer_type``, ``rawdata_columns``).

    Returns
    -------
    tuple[dict[str, str], dict[str, dict]]
        ``(col_map, q_pos_to_meta)`` — ``q_pos_to_meta`` map tham chiếu câu hỏi
        → entry metadata của câu đó.
    """
    col_map: dict[str, str] = {}
    q_pos_to_meta: dict[str, dict] = {}
    for meta in metadata.get("questions", {}).values():
        pos = meta.get("position")
        if pos is None:
            continue
        key          = f"q{pos}"
        label        = meta.get("label") or key
        atype        = meta.get("answer_type", "")
        rawdata_cols = meta.get("rawdata_columns", [])

        # Binary-MA: multiple rawdata_columns (one per choice code).
        # Keep col_map pointing to label; banner / generator handle each column
        # individually via q_meta["rawdata_columns"].
        is_ma_binary = atype == "MA" and len(rawdata_cols) > 1
        primary = label if is_ma_binary else (rawdata_cols[0] if rawdata_cols else label)

        col_map[key]       = primary
        q_pos_to_meta[key] = meta
        if label and label != key:
            col_map[label]       = primary
            q_pos_to_meta[label] = meta
    return col_map, q_pos_to_meta


# ── Step ───────────────────────────────────────────────────────────────────────

class TableStep(Step):
    """Bước table của pipeline: datatable.json + rawdata + metadata → bảng chéo,
    datatable.xlsx và chart_data.json.

    Được ``surveyflow.pipeline.Pipeline`` dùng theo thứ tự ``compute()`` →
    ``render_xlsx()`` → ``render_chart_data()`` (``run()`` = compute +
    render_xlsx, giữ cho tương thích ngược). Tách compute/render để caller khác
    (VD APDP preview/API) có thể chỉ tính rồi đọc ``table_results``, hoặc
    render xlsx sau từ ``table_results`` đã lưu.

    Context đọc vào (inputs)
    ------------------------
    df : pd.DataFrame
        Rawdata respondent (sau derived variables).
    metadata : dict
        Nội dung metadata.json.
    datatable_config : list[dict] | dict
        Nội dung datatable.json (mảng table item, hoặc 1 item đơn).
    output_dir : str
        Thư mục ghi datatable.xlsx / chart_data.json (thư mục version). Mặc định ``"."``.
    table_indices : list[int] | None
        (tuỳ chọn) Chỉ số table item cần tính; None = tất cả.
    datasets : dict | None
        (tuỳ chọn) ``{tên: (df, metadata)}`` các dataset stack (derived.json
        ``"op": "stack"``) cho table item có field ``"dataset"``.
    data_dir : str | None
        (tuỳ chọn) Thư mục data chứa weights.csv.
    lang : str
        (tuỳ chọn) Ngôn ngữ label, mặc định ``"vi"``.
    version : str
        (tuỳ chọn) Version, nhúng vào chart_data.json.
    _table_computed / table_results
        Đầu vào của ``render_xlsx`` (xem method đó).

    Context ghi ra (compute)
    ------------------------
    table_results : list[dict]
        Kết quả bảng chéo dạng JSON-serialisable.
    _table_computed : list[dict]
        Object thô cho ``render_xlsx`` (dùng nội bộ).
    _custom_defs : dict[str, list]
        Map ``label → choices`` từ các item ``_custom_defs``.
    _weights_cache : dict
        Cache weights.csv đã đọc (dùng nội bộ).

    Context ghi ra (render_xlsx)
    ----------------------------
    datatable_path : str
        Đường dẫn datatable.xlsx.

    Context ghi ra (render_chart_data)
    ----------------------------------
    chart_data_path : str
        Đường dẫn chart_data.json.
    """

    def compute(self, context: dict[str, Any]) -> dict[str, Any]:
        """Tính bảng chéo cho các table item được chọn. Không ghi file — chỉ trả dữ liệu có cấu trúc.

        Với mỗi table item kiểu datatable (item không có ``"type"`` coi là
        ``"datatable"``; bỏ qua item ``_custom_defs`` và type khác như quota):

        1. Chọn data: field ``"dataset"`` → dùng dataset stack tương ứng trong
           ``context["datasets"]``, ngược lại dùng ``df``/``metadata`` gốc.
        2. Áp ``"filter"`` cấp table — giới hạn TOÀN BỘ tập respondent của table
           này (mọi cột banner, kể cả Total trần, VÀ mọi phép tính stub) về 1
           tập con. Cùng schema ``{"and"/"or"/"question"+"codes"+"op"}`` với
           choices của ``_custom_defs`` (xem ``banner_builder.eval_filter``), lồng
           AND/OR tuỳ ý. Nhờ vậy cột "Total" của table appendix theo từng brand
           chỉ cần là entry trần ``{"label": "Total", "filter": null}`` (Total
           trần → tự ``is_total=True``, xem ``banner_builder.build_banner``) thay
           vì phải lặp cách "groups"/"conditions"+"is_total" trên từng cột.
           ``table_df`` (không phải ``df`` dùng chung) được dùng cho MỌI thứ phía
           sau trong vòng lặp này — mask banner lẫn tính stub — để index khớp
           nhau; table item khác trong cùng lần chạy không bị ảnh hưởng (``df``
           không bao giờ bị sửa).
        3. Gắn trọng số (``"weight"``, xem ``_attach_weight``) và dựng sig_config
           (``_sig_config_from_tables``).
        4. Build banner; nest thêm dòng matrix nếu có ``banner_matrix`` hoặc
           ``matrix_orientation == "horizontal"`` (lấy câu matrix đầu tiên trong
           stub, nhóm/ẩn dòng theo ``matrix_rows``; không tìm thấy → cảnh báo);
           ``hide_zero_cols`` → bỏ cột rỗng.
        5. ``sig_direction`` (``"rows"`` mặc định: so sánh brand; ``"columns"``:
           so sánh demographic trong từng brand — đánh ký tự cột riêng theo
           từng brand).
        6. ``compute_table`` tính các block; ``hide_zero_rows`` → bỏ dòng toàn 0.

        Lọc table
        ---------
        ``context["table_indices"]`` (list[int] | None)
            Chỉ số trong mảng datatable_config cần tính (chỉ số ngoài khoảng
            hoặc không phải datatable bị bỏ qua). None (mặc định) → tính tất cả.

        Parameters
        ----------
        context : dict[str, Any]
            Context pipeline. Đọc: ``df``, ``metadata``, ``datatable_config``,
            ``table_indices``, ``datasets``, ``data_dir``, ``lang``. Ghi:
            ``_custom_defs``, ``_weights_cache``, ``_table_computed``,
            ``table_results`` (mỗi item: ``table_index``, ``title``,
            ``sub_title``, ``banner_cols``, ``blocks``, ``tables``,
            ``appendix_format`` (mặc định ``"default"``), ``appendix_logo``
            (mặc định ``"acecook"``), ``is_appendix``, ``stub``).

        Returns
        -------
        dict[str, Any]
            Chính ``context`` đã cập nhật.

        Raises
        ------
        ValueError
            Khi table item tham chiếu ``"dataset"`` không có trong
            ``context["datasets"]``.
        WeightConfigError
            Khi trọng số không hợp lệ (xem ``_attach_weight``).
        SigConfigError
            Khi option sig test không hợp lệ (xem ``_sig_config_from_tables``).
        """
        t_compute_start = time.perf_counter()

        df         = context["df"]
        metadata   = context["metadata"]
        raw_config = context["datatable_config"]

        all_configs: list[dict] = raw_config if isinstance(raw_config, list) else [raw_config]

        # Extract _custom_defs lookup — used by Nhóm 2 (custom_ref banner resolution)
        custom_defs: dict[str, list] = {}
        for _item in all_configs:
            if "_custom_defs" in _item:
                for _defn in _item["_custom_defs"]:
                    custom_defs[_defn["label"]] = _defn.get("choices", [])
        context["_custom_defs"] = custom_defs

        # Only process datatable-type configs; skip _custom_defs blocks and quota/unknown types.
        # Items without a "type" field are treated as "datatable" (backwards compatibility).
        _DATATABLE_TYPES = {"datatable", None}
        def _is_datatable(cfg: dict) -> bool:
            """True nếu ``cfg`` là table item kiểu datatable (không phải ``_custom_defs``, ``type`` là ``"datatable"`` hoặc không có)."""
            return "_custom_defs" not in cfg and cfg.get("type") in _DATATABLE_TYPES

        # Filter to requested indices (preserve original index for reference)
        indices = context.get("table_indices")   # list[int] | None
        if indices is not None:
            selected = [
                (i, all_configs[i]) for i in indices
                if 0 <= i < len(all_configs) and _is_datatable(all_configs[i])
            ]
        else:
            selected = [(i, cfg) for i, cfg in enumerate(all_configs) if _is_datatable(cfg)]

        base_df, base_metadata = df, metadata
        base_lookup = _build_lookup_maps(metadata)
        datasets: dict = context.get("datasets") or {}
        ds_lookup: dict = {}

        computed: list[dict] = []   # raw objects → consumed by render_xlsx
        results:  list[dict] = []   # serialised  → consumed by API / preview

        for cfg_idx, (orig_idx, cfg) in enumerate(selected, 1):
            sub_title = cfg.get("sub_title", "")
            tag       = f"[{cfg_idx}/{len(selected)}] {sub_title or 'config'}"

            # "dataset": run this table item on a stacked dataset built by
            # derived.json ("op": "stack") instead of the respondent-level data.
            ds_name = cfg.get("dataset")
            if ds_name:
                if ds_name not in datasets:
                    raise ValueError(
                        f"{tag}: dataset '{ds_name}' not found — define it in "
                        f"data/derived.json with \"op\": \"stack\" (available: {sorted(datasets)})")
                df, metadata = datasets[ds_name]
                if ds_name not in ds_lookup:
                    ds_lookup[ds_name] = _build_lookup_maps(metadata)
                col_map, q_pos_to_meta = ds_lookup[ds_name]
                logger.info("%s — dataset '%s' (%d rows)", tag, ds_name, len(df))
            else:
                df, metadata = base_df, base_metadata
                col_map, q_pos_to_meta = base_lookup

            # Table-level filter — restricts THIS table's entire respondent
            # population (every banner column, including a bare Total, AND
            # every stub cross-tab) to a subset via datatable.json's "filter"
            # field. Same {"and"/"or"/"question"+"codes"+"op"} schema as
            # _custom_defs choices (see banner_builder.eval_filter) — nesting
            # to arbitrary depth and both AND/OR are supported. This is what
            # lets a per-brand appendix table's "Total" entry stay a plain
            # {"label": "Total", "filter": null} banner entry (bare Total →
            # automatically is_total=True, see banner_builder.build_banner)
            # instead of needing the "groups"/"conditions"+"is_total" workaround
            # repeated on every single banner column. table_df (not the shared
            # df) is used for EVERYTHING below in this iteration — banner
            # masks and stub computation alike — so indices stay aligned; other
            # table items in the same run are unaffected (df itself is never
            # mutated).
            table_filter = cfg.get("filter")
            if table_filter:
                table_mask = eval_filter(df, table_filter, q_pos_to_meta, col_map)
                table_df   = df[table_mask]
                logger.info("%s — table filter: %d/%d respondents", tag, len(table_df), len(df))
            else:
                table_df = df

            # Table-level weighting (datatable.json "weight") — see _attach_weight.
            table_df = _attach_weight(table_df, cfg.get("weight"), context.get("data_dir"),
                                      tag, context.setdefault("_weights_cache", {}))

            sig_config = _sig_config_from_tables(cfg, tag)

            t0 = time.perf_counter()
            logger.info("%s — building banner …", tag)
            banner_cols = build_banner(cfg, table_df, col_map=col_map, q_pos_to_meta=q_pos_to_meta,
                                       custom_defs=custom_defs)

            bm = cfg.get("banner_matrix")
            if bm:
                banner_cols = nest_banner_with_matrix_rows(
                    base_columns    = banner_cols,
                    matrix_question = bm["question"],
                    df              = table_df,
                    q_pos_to_meta   = q_pos_to_meta,
                    col_map         = col_map,
                    groups          = bm.get("groups"),
                )

            mx_orient = cfg.get("matrix_orientation", "vertical")
            if mx_orient == "horizontal":
                stub_cfgs = cfg.get("stub", [])
                mx_q = next(
                    (sc["question"] for sc in stub_cfgs
                     if sc.get("question") and
                     q_pos_to_meta.get(sc["question"], {}).get("answer_type", "") in {"Matrix_SA", "Matrix_MA", "Matrix_NUM"}),
                    None,
                )
                if mx_q:
                    banner_cols = nest_banner_with_matrix_rows(
                        base_columns    = banner_cols,
                        matrix_question = mx_q,
                        df              = table_df,
                        q_pos_to_meta   = q_pos_to_meta,
                        col_map         = col_map,
                        groups          = cfg.get("matrix_rows"),  # Feature 1: show/hide/combine rows
                    )
                else:
                    logger.warning(
                        "%s — matrix_orientation='horizontal' nhưng không tìm thấy matrix question trong stub",
                        tag,
                    )

            if cfg.get("hide_zero_cols"):
                banner_cols = _drop_empty_columns(banner_cols, table_df)

            # Feature 6: sig_direction — "rows" (compare brands, default) | "columns" (compare demographics per brand)
            sig_direction = cfg.get("sig_direction", "rows")
            sig_config["sig_direction"] = sig_direction
            if sig_direction == "columns":
                brand_idx: dict[str, int] = {}
                col_letters: dict[int, str] = {}
                for _i, _bc in enumerate(banner_cols):
                    if _bc.is_total or _bc.from_total:
                        continue
                    _key = _bc.matrix_row_code or ("|".join(_bc.matrix_row_codes) if _bc.matrix_row_codes else _bc.subgroup_label)
                    _idx = brand_idx.get(_key, 0)
                    col_letters[_i] = _letter(_idx)
                    brand_idx[_key] = _idx + 1
                sig_config["col_letters"] = col_letters

            logger.info("%s — banner: %d columns  (%.2fs)", tag, len(banner_cols),
                        time.perf_counter() - t0)

            t0 = time.perf_counter()
            logger.info("%s — computing cross-tabs …", tag)
            blocks = compute_table(
                stub_configs   = cfg.get("stub", []),
                banner_cols    = banner_cols,
                df             = table_df,
                metadata       = metadata,
                sig_config     = sig_config,
                col_map        = col_map,
                q_pos_to_meta  = q_pos_to_meta,
                tag            = tag,
                custom_defs    = context.get("_custom_defs"),
                lang           = context.get("lang", "vi"),
            )
            logger.info("%s — cross-tabs: %d blocks  (%.2fs)", tag, len(blocks),
                        time.perf_counter() - t0)
            if cfg.get("hide_zero_rows"):
                blocks = _drop_zero_rows(blocks)

            computed.append({
                "orig_idx":   orig_idx,
                "cfg":        cfg,
                "banner_cols": banner_cols,
                "blocks":     blocks,
            })

        context["_table_computed"] = computed

        # Always build JSON-serialisable table_results so callers (APDP preview,
        # API, or xlsx export) can read structured data without a second compute().
        t0 = time.perf_counter()
        logger.info("Serialising to dict …")
        context["table_results"] = [
            {
                "table_index":       item["orig_idx"],
                "title":       item["cfg"].get("title", ""),
                "sub_title":   item["cfg"].get("sub_title", ""),
                "banner_cols": [bc.to_dict() for bc in item["banner_cols"]],
                "blocks":      [b.to_dict()  for b  in item["blocks"]],
                "tables":      item["cfg"].get("tables", []),
                "appendix_format": item["cfg"].get("appendix_format", "default"),
                "appendix_logo":   item["cfg"].get("appendix_logo", "acecook"),
                "is_appendix": bool(item["cfg"].get("is_appendix")),
                "stub":        item["cfg"].get("stub", []),
                # needed again by render_xlsx when it runs from stored
                # table_results (APDP export path) instead of in-process
                "weight":        item["cfg"].get("weight"),
                "content_sheet": item["cfg"].get("content_sheet", True),
                "dataset":       item["cfg"].get("dataset"),
            }
            for item in computed
        ]
        logger.info("Serialised  (%.2fs)", time.perf_counter() - t0)

        logger.info("compute() done  (%.2fs total)", time.perf_counter() - t_compute_start)
        return context

    def render_xlsx(self, context: dict[str, Any]) -> dict[str, Any]:
        """Ghi datatable.xlsx vào ``context["output_dir"]``.

        Mỗi table item × mỗi sheet đang bật (``enabled`` khác False) trong
        ``tables`` = 1 worksheet tên ``"{sub_title} - {sheet}"`` (cắt ngắn/đánh
        số bằng ``_safe_sheet_name``); item không có ``tables`` dùng 1 sheet mặc
        định ``"Table"`` (percentage, không sig). Sheet "Content" (mục lục có
        hyperlink) đứng đầu workbook, bật mặc định; bất kỳ table item nào có
        ``"content_sheet": false`` sẽ tắt nó cho cả workbook. Được pipeline gọi
        sau ``compute()``.

        Thứ tự ưu tiên nguồn dữ liệu
        ----------------------------
        1. ``_table_computed`` — object Python do ``compute()`` tạo trong cùng
           process. Nhanh: không cần dựng lại.
        2. ``table_results`` — JSON do 1 lần ``compute()`` trước đó tạo, VD đọc
           từ storage trong 1 job export APDP riêng. Được dựng lại qua
           ``_from_table_results()`` trước khi render.

        Parameters
        ----------
        context : dict[str, Any]
            Context pipeline. Đọc: ``_table_computed`` hoặc ``table_results``,
            ``output_dir`` (mặc định ``"."``, tự tạo nếu chưa có). Ghi:
            ``datatable_path``.

        Returns
        -------
        dict[str, Any]
            Chính ``context`` đã cập nhật.

        Raises
        ------
        ValueError
            Khi context không có cả ``_table_computed`` lẫn ``table_results``.
        """
        t_render_start = time.perf_counter()

        if "_table_computed" in context:
            computed = context["_table_computed"]
        elif "table_results" in context:
            logger.info("render_xlsx: reconstructing from table_results JSON …")
            computed = self._from_table_results(context["table_results"])
        else:
            raise ValueError(
                "render_xlsx() requires either '_table_computed' or 'table_results' in context."
            )

        out_dir  = Path(context.get("output_dir", "."))
        out_dir.mkdir(parents=True, exist_ok=True)

        wb = Workbook()
        wb.remove(wb.active)
        used_sheet_names: set[str] = set()

        # Content sheet (index with hyperlinks) — on by default; any table item
        # with "content_sheet": false turns it off for the workbook.
        want_content = all(item["cfg"].get("content_sheet", True) is not False
                           for item in computed)
        content_ws = None
        content_entries: list[dict] = []
        if want_content:
            content_ws = wb.create_sheet(title=CONTENT_SHEET)
            used_sheet_names.add(CONTENT_SHEET)

        for item in computed:
            cfg         = item["cfg"]
            banner_cols = item["banner_cols"]
            blocks      = item["blocks"]
            sub_title   = cfg.get("sub_title", "")

            tables = cfg.get("tables", [
                {"sheet": "Table", "cell_content": "percentage", "show_sig": False, "enabled": True}
            ])
            entry = {"cfg": cfg, "blocks": blocks, "sheets": []}
            content_entries.append(entry)
            for tbl in tables:
                if not tbl.get("enabled", True):
                    continue
                base_name  = tbl.get("sheet", "Sheet")
                sheet_name = _safe_sheet_name(sub_title, base_name, used_sheet_names)
                t0 = time.perf_counter()
                logger.info("Writing sheet: %s …", sheet_name)
                ws = wb.create_sheet(title=sheet_name)
                block_rows = _write_sheet(ws, cfg, tbl, banner_cols, blocks)
                entry["sheets"].append((sheet_name, base_name, block_rows))
                logger.info("  → %s done  (%.2fs)", sheet_name, time.perf_counter() - t0)

        if content_ws is not None:
            _write_content_sheet(content_ws, content_entries)

        output_path = str(out_dir / "datatable.xlsx")
        t0 = time.perf_counter()
        logger.info("Saving workbook …")
        wb.save(output_path)
        logger.info("Saved → %s  (%.2fs)", output_path, time.perf_counter() - t0)
        logger.info("render_xlsx() done  (%.2fs total)", time.perf_counter() - t_render_start)

        context["datatable_path"] = output_path
        return context

    def render_chart_data(self, context: dict[str, Any]) -> dict[str, Any]:
        """Ghi chart_data.json cạnh datatable.xlsx.

        Đọc ``table_results`` từ context (luôn có sau ``compute()``) và xuất JSON
        dạng sẵn sàng vẽ chart cho bộ sinh PPT (appendix, Workflow D) và các
        công cụ khác, qua ``chart_data_exporter.export_chart_data``. Không có
        ``table_results`` → log cảnh báo và bỏ qua. Tên survey lấy từ tên thư
        mục cha của ``output_dir`` (``output/SURVEY_NAME/vX`` → ``SURVEY_NAME``).

        Parameters
        ----------
        context : dict[str, Any]
            Context pipeline. Đọc: ``table_results``, ``output_dir`` (mặc định
            ``"."``), ``version`` (mặc định ``""``), ``metadata``, ``lang``
            (mặc định ``"vi"``). Ghi: ``chart_data_path``.

        Returns
        -------
        dict[str, Any]
            Chính ``context`` đã cập nhật.
        """
        from surveyflow.steps.table.chart_data_exporter import export_chart_data

        table_results = context.get("table_results")
        if not table_results:
            logger.warning("render_chart_data: no table_results in context, skipping.")
            return context

        out_dir     = Path(context.get("output_dir", "."))
        survey_name = out_dir.parent.name
        version     = context.get("version", "")

        chart_data_path = export_chart_data(
            table_results = table_results,
            output_dir    = out_dir,
            survey_name   = survey_name,
            version       = version,
            metadata      = context.get("metadata"),
            lang          = context.get("lang", "vi"),
        )
        logger.info("chart_data.json → %s", chart_data_path)
        context["chart_data_path"] = chart_data_path
        return context

    # ── JSON → Python object reconstruction ───────────────────────────────────

    def _from_table_results(self, table_results: list[dict]) -> list[dict]:
        """Dựng lại danh sách computed nội bộ từ JSON table_results.

        Được ``render_xlsx()`` gọi khi không có ``_table_computed`` — tức khi job
        export APDP đọc table_results.json đã lưu trước đó thay vì chạy lại
        ``compute()``. Lưu ý ``cfg`` dựng lại chỉ gồm ``title``, ``sub_title``,
        ``tables`` (các field khác của table item không có trong table_results).

        Parameters
        ----------
        table_results : list[dict]
            Giá trị ``context["table_results"]`` do ``compute()`` tạo.

        Returns
        -------
        list[dict]
            Danh sách cùng dạng với ``_table_computed`` (``orig_idx``, ``cfg``,
            ``banner_cols``, ``blocks``) để ``render_xlsx()`` dùng không cần sửa.
        """
        computed: list[dict] = []
        for item in table_results:
            banner_cols = [self._bc_from_dict(d)    for d in item.get("banner_cols", [])]
            blocks      = [self._block_from_dict(d) for d in item.get("blocks", [])]
            cfg = {
                "title":     item.get("title", ""),
                "sub_title": item.get("sub_title", ""),
                "tables":    item.get("tables", []),
            }
            # options render_xlsx reads (weight → "Weighted by" line + sig
            # legend; content_sheet → Content sheet on/off)
            for key in ("weight", "content_sheet"):
                if key in item:
                    cfg[key] = item[key]
            computed.append({
                "orig_idx":    item.get("table_index", 0),
                "cfg":         cfg,
                "banner_cols": banner_cols,
                "blocks":      blocks,
            })
        return computed

    @staticmethod
    def _bc_from_dict(d: dict) -> BannerColumn:
        """Dựng lại BannerColumn từ output của ``to_dict()``.

        ``mask`` được đặt là Series rỗng — mask chỉ cần trong ``compute()``,
        không cần khi render, nên an toàn cho ``render_xlsx()``. Các field liên
        quan matrix row (``matrix_row_code``...) không được khôi phục.

        Parameters
        ----------
        d : dict
            Dict banner column: ``group_label``, ``label`` (→ subgroup_label),
            ``letter``, ``is_total``, ``level_labels``, ``from_total``.

        Returns
        -------
        BannerColumn
        """
        return BannerColumn(
            group_label    = d.get("group_label", ""),
            subgroup_label = d.get("label", ""),
            letter         = d.get("letter", ""),
            mask           = pd.Series(dtype=bool),   # dummy — not used in render
            is_total       = d.get("is_total", False),
            level_labels   = d.get("level_labels", []),
            from_total     = d.get("from_total", False),
        )

    @staticmethod
    def _row_from_dict(d: dict) -> StubRow:
        """Dựng lại StubRow từ format mảng của ``to_dict()`` → format dict nội bộ.

        ``values``/``counts``/``sig_marks`` dạng mảng theo cột được đổi thành
        dict ``{chỉ_số_cột: giá_trị}``; count nguyên giữ kiểu int; sig mark rỗng bị bỏ.

        Parameters
        ----------
        d : dict
            Dict row: ``label``, ``row_type`` (mặc định ``"percent"``), ``code``,
            ``values``, ``counts``, ``sig_marks``.

        Returns
        -------
        StubRow
        """
        values_arr = d.get("values", [])
        counts_arr = d.get("counts", [])
        sig_arr    = d.get("sig_marks", [])
        return StubRow(
            label     = d.get("label", ""),
            row_type  = d.get("row_type", "percent"),
            code      = d.get("code"),
            values    = {i: float(v) for i, v in enumerate(values_arr)},
            counts    = {i: (int(v) if float(v).is_integer() else float(v))
                         for i, v in enumerate(counts_arr)},
            sig_marks = {i: s for i, s in enumerate(sig_arr) if s},
        )

    @staticmethod
    def _stub_from_dict(d: dict) -> StubBlock:
        """Dựng lại StubBlock từ output của ``to_dict()``.

        Parameters
        ----------
        d : dict
            Dict block: ``question``, ``label``, ``answer_type``, ``rows``.

        Returns
        -------
        StubBlock
        """
        return StubBlock(
            question_code  = d.get("question", ""),
            question_label = d.get("label", ""),
            answer_type    = d.get("answer_type", ""),
            rows           = [TableStep._row_from_dict(r) for r in d.get("rows", [])],
        )

    @staticmethod
    def _block_from_dict(d: dict) -> StubBlock | RowGroupBlock | RankingBlock:
        """Dựng lại đúng loại block từ output của ``to_dict()``.

        Phân nhánh theo ``d["type"]`` (mặc định ``"stub"``):

        - ``"stub"``      → StubBlock
        - ``"row_group"`` → RowGroupBlock  (sub_blocks → list StubBlock)
        - ``"ranking"``   → RankingBlock   (sub_blocks → list StubBlock; ``mode`` mặc định ``"rank_dist"``)

        Parameters
        ----------
        d : dict
            Dict block đã serialize.

        Returns
        -------
        StubBlock | RowGroupBlock | RankingBlock
        """
        btype = d.get("type", "stub")
        if btype == "row_group":
            return RowGroupBlock(
                row_label  = d.get("row_label", ""),
                row_code   = d.get("row_code", ""),
                sub_blocks = [TableStep._stub_from_dict(b) for b in d.get("sub_blocks", [])],
            )
        if btype == "ranking":
            return RankingBlock(
                question_code  = d.get("question", ""),
                question_label = d.get("label", ""),
                answer_type    = d.get("answer_type", "ranking"),
                mode           = d.get("mode", "rank_dist"),
                sub_blocks     = [TableStep._stub_from_dict(b) for b in d.get("sub_blocks", [])],
            )
        # default → stub
        return TableStep._stub_from_dict(d)

    def run(self, context: dict[str, Any]) -> dict[str, Any]:
        """Giữ tương thích ngược: chạy ``compute()`` + ``render_xlsx()`` trong 1 lần gọi (không xuất chart_data.json).

        Parameters
        ----------
        context : dict[str, Any]
            Context pipeline (xem docstring class để biết key đọc/ghi).

        Returns
        -------
        dict[str, Any]
            ``context`` đã có ``table_results``, ``_table_computed``, ``datatable_path``.
        """
        context = self.compute(context)
        context = self.render_xlsx(context)
        return context
