"""Parse data_export.csv (prepare_survey_data_file) → rawdata.csv + metadata đã annotate.

Đây là đường ingestion **export** (đường chuẩn hiện nay). Input là file
``data_export.csv`` định dạng QMe (vài dòng tiêu đề, dòng header có ô đầu ``"Approve"``,
các dòng chú thích sub-label/kind, rồi tới các dòng data). Thứ tự gọi trong
``IngestionStep._run_export``:

1. ``parse_export_csv``          : file CSV → DataFrame sạch (header đã vá multiplenumber,
   cột FT reply/AI-probing đã được đặt tên).
2. ``patch_metadata``            : thêm ``system_columns``, bỏ câu thông tin cá nhân.
3. ``convert_export_to_rawdata`` : chọn/sắp xếp cột theo label metadata, mã hoá MA nhị phân.
4. ``recode_area_questions``     : recode câu khu vực (text tỉnh → mã QMe).
5. ``annotate_rawdata_columns``  : ghi ``rawdata_columns`` / ``rawdata_other_columns``
   vào metadata.json.
6. ``rename_matrix_columns``     : đổi tên cột matrix ``A6_08`` → ``A6_r8``.

Các cột thông tin cá nhân (``PERSONAL_COLS``) luôn bị loại khỏi rawdata.csv.
"""

from __future__ import annotations

import csv as _csv
import io as _io
import json
import logging
import pathlib
import re

logger = logging.getLogger(__name__)

# ── Personal information columns — always excluded from rawdata.csv ──────────

PERSONAL_COLS: set[str] = {
    "Panel ID", "Panel FB", "Panel Email", "Panel Phone",
    "Panel Age", "Panel Gender", "Panel Area", "Panel Income",
    "User name", "IP address (Public user)",
    "Contact person", "Email", "Telephone number", "Manager",
    "Others 1", "Others 2", "Others 3", "Others 4",
    "User Latitude", "User Longitude",
    "Store Latitude", "Store Longitude",
    "Detect fake GPS",
    "Check in", "Check in system", "Check out", "Distance",
    "phone",
}

# ── Area-recode constants (QMe 63-province code list) ────────────────────────
# Imported lazily to avoid circular imports; used in recode_area_questions().
# Source of truth: metadata_parser.AREA_BASE_CHOICES + data_parser._AREA_ALIASES

# ── Column-classification helpers ────────────────────────────────────────────

def is_other_col(col: str, label: str) -> bool:
    """Trả về True nếu *col* là cột mở "other" (other_text) của câu có *label*.

    Phần hậu tố sau label phải kết thúc bằng ``_o{digits}``; mọi ký tự nằm giữa label
    và ``_o{digits}`` chỉ được là dấu gạch dưới / chữ số (VD row-code ``_01``). Quy tắc
    này ngăn 1 cột như ``TVC_aware_source_o9`` bị label ``TVC_aware`` nhận nhầm.

    Được ``convert_export_to_rawdata`` và ``annotate_rawdata_columns`` dùng để tách cột
    thường và cột other.

    Parameters
    ----------
    col : str
        Tên cột trong export/rawdata (giả định đã bắt đầu bằng *label*).
    label : str
        Label câu hỏi (field ``label`` trong metadata).

    Returns
    -------
    bool
    """
    suffix = col[len(label):]
    m = re.search(r"_o(\d+)$", suffix)
    if not m:
        return False
    pre = suffix[: len(suffix) - len(m.group(0))]
    return bool(re.fullmatch(r"[_\d]*", pre))


def row_num_from_col(col: str, parent_label: str) -> int | None:
    """Lấy số row đứng đầu trong phần hậu tố của cột sau *parent_label*.

    ``'Foo_01'`` → 1,  ``'Foo_01_3'`` → 1,  ``'Foo_01_o5'`` → 1,  ``'Foo'`` → None

    Dùng để gom cột câu matrix theo row (mã hoá Matrix_MA, gán ``rawdata_columns``
    cho từng sub-question).

    Parameters
    ----------
    col : str
        Tên cột.
    parent_label : str
        Label câu matrix cha.

    Returns
    -------
    int | None
        Số row, hoặc None nếu hậu tố không bắt đầu bằng ``_{digits}``.
    """
    suffix = col[len(parent_label):]
    m = re.match(r"_(\d+)", suffix)
    return int(m.group(1)) if m else None


def _encode_ma_group(df, cols: list) -> None:
    """Mã hoá MA nhị phân (in-place) cho 1 nhóm cột lựa chọn.

    Quy tắc: nếu BẤT KỲ cột nào trong nhóm khác null ở 1 dòng → điền NaN → 0
             (respondent có trả lời câu nhưng không chọn lựa chọn này).
             Nếu TẤT CẢ cột đều null → giữ NaN (respondent bị skip cả câu).
    Giá trị được ép sang số (``pd.to_numeric(errors="coerce")``) trước khi xét.

    Parameters
    ----------
    df : pd.DataFrame
        DataFrame rawdata, bị sửa in-place.
    cols : list
        Tên các cột lựa chọn của 1 câu MA (hoặc 1 row của Matrix_MA).

    Returns
    -------
    None
    """
    import numpy as np
    import pandas as pd

    numeric = df[cols].apply(pd.to_numeric, errors="coerce")
    all_nan = numeric.isna().all(axis=1)
    filled  = numeric.fillna(0)
    filled.loc[all_nan] = np.nan
    df[cols] = filled


# ── Multiplenumber group detection ───────────────────────────────────────────

_SUB_IDX_RE = re.compile(r"^Q\d+_(\d+)$")


def _patch_multiplenumber_headers(header: list, sub_labels: list) -> list:
    """Đổi tên các cột của nhóm multiplenumber để mỗi lựa chọn có label riêng.

    Trong data_export.csv, 1 câu multiplenumber (VD D2 có 2 lựa chọn) xuất hiện dạng:
      header:    ['D2',    '',      ...]
      sub-label: ['Q25_1', 'Q25_2', ...]

    Hàm đổi tên thành ['D2_n1', 'D2_n2', ...] để giữ lại đủ mọi cột lựa chọn (nếu không
    các cột header rỗng sẽ bị bỏ). Quy tắc nhận diện: 1 cột header khác rỗng có
    sub-label ``Q{n}_1`` và các cột ngay sau có header rỗng với sub-label ``Q{n}_2``,
    ``Q{n}_3``, … (cùng Q-base). Nhóm chỉ có 1 cột thì không đổi tên.

    Dấu ``n`` (thay vì hậu tố trần ``{label}_{k}``) tồn tại để tránh 1 va chạm có thật
    trong data production: cột category-1 của 1 câu multiplenumber (VD ``D5_1``) có thể
    trùng tên y hệt với 1 câu hoàn toàn khác có label riêng (1 survey thực sự có cả "D5"
    — category 1 tên "D5_1" — LẪN 1 câu không liên quan có label chính là "D5_1").
    Khi đó ``annotate_rawdata_columns`` gán nhầm cột đó cho câu sai qua cơ chế
    longest-label-wins khớp chính xác. Không label QMe thật nào tự nhiên có dạng
    ``D5_n1``, nên hậu tố này không thể va chạm theo cách tương tự. ``_ma_col_map``
    (banner_builder.py) bỏ chữ ``n`` khi map cột về code lựa chọn.

    Được ``parse_export_csv`` gọi.

    Parameters
    ----------
    header : list
        Dòng header thô (tách theo dấu phẩy).
    sub_labels : list
        Dòng sub-label (chứa ``Q{n}_{k}``) ngay sau header; có thể rỗng (khi đó không
        đổi gì).

    Returns
    -------
    list
        Bản sao header đã vá.
    """
    patched = list(header)
    i = 0
    while i < len(patched):
        h = patched[i]
        s = sub_labels[i] if i < len(sub_labels) else ""
        m = _SUB_IDX_RE.match(s)
        if h and m and m.group(1) == "1":
            q_base = s[: s.rfind("_")]   # e.g. 'Q25'
            group  = [i]
            j = i + 1
            while j < len(patched):
                hj = patched[j]
                sj = sub_labels[j] if j < len(sub_labels) else ""
                mj = _SUB_IDX_RE.match(sj)
                if hj == "" and mj and sj.startswith(q_base + "_"):
                    group.append(j)
                    j += 1
                else:
                    break
            if len(group) > 1:
                for k, col_idx in enumerate(group, 1):
                    patched[col_idx] = f"{h}_n{k}"
            i = j
        else:
            i += 1
    return patched


_REPLY_RE = re.compile(r"^\s*Reply\s*\d+", re.IGNORECASE)


def _name_reply_probing_columns(raw_header: list, header: list, annot_rows: list) -> list:
    """Đặt tên cho các cột phụ không có header của câu FT (nếu không sẽ bị bỏ).

    * Cột "Reply n - …" (FT có nhiều ô trả lời) → ``<Q>_Reply_1``, ``<Q>_Reply_2``…
      theo thứ tự cột. Nếu chính cột ``<Q>`` đã là ô trả lời thứ nhất (có nhãn
      "Reply …" bên dưới) thì cột phụ được đánh số từ ``_Reply_2``;
    * FT có AI-probing: cột "Initial comment" → ``<Q>_Initial_comment`` (cột của chính
      câu hỏi là cột "Content" cuối cùng); các cột probing khác (questionnaire, các lượt
      probing, summary) vẫn không tên / bị bỏ.

    ``<Q>`` là header khác rỗng gần nhất bên trái. Cột thuộc header thông tin cá nhân
    (PERSONAL_COLS) không bao giờ được đặt tên, nên vẫn nằm ngoài rawdata như trước.
    Tên đã tồn tại thì không gán lại. Được ``parse_export_csv`` gọi khi có ít nhất 1 dòng
    chú thích giữa header và data. Loại cột được nhận theo NỘI DUNG ô ở bất kỳ dòng chú
    thích nào (export QMe có khi 1 dòng "Content/Initial comment…", có khi thêm 1 dòng
    "Reply n - …" phía trên), không theo vị trí dòng.

    Parameters
    ----------
    raw_header : list
        Dòng header thô (chưa vá multiplenumber) — dùng để xác định ``<Q>``.
    header : list
        Header đã vá multiplenumber; chỉ các ô còn rỗng mới được đặt tên.
    annot_rows : list[list]
        Các dòng chú thích giữa header và dòng data đầu tiên (VD dòng sub-label
        ``"Reply 1 - …"`` và/hoặc dòng loại cột ``"Content"``, ``"Images"``,
        ``"Initial comment"``).

    Returns
    -------
    list
        Bản sao ``header`` đã bổ sung tên.
    """
    out = list(header)
    used = set(h for h in out if h)
    owner = ""
    counters: dict[str, int] = {}
    n_named = 0
    for j, h in enumerate(raw_header):
        h = h.strip()
        if h:
            owner = h
            # the question's own column can already be reply box #1
            # ("Reply 1 - …" under it) → extra boxes are numbered from 2
            own_cells = [r[j].strip() for r in annot_rows if j < len(r)]
            if any(_REPLY_RE.match(c) for c in own_cells):
                counters[owner] = 1
            continue
        if not owner or out[j] or owner in PERSONAL_COLS:
            continue
        cells = [r[j].strip() for r in annot_rows if j < len(r)]
        name = ""
        if any(_REPLY_RE.match(c) for c in cells):
            counters[owner] = counters.get(owner, 0) + 1
            name = f"{owner}_Reply_{counters[owner]}"
        elif any(c.lower() == "initial comment" for c in cells):
            name = f"{owner}_Initial_comment"
        if name and name not in used:
            out[j] = name
            used.add(name)
            n_named += 1
    if n_named:
        logger.info("parse_export_csv: kept %d FT reply / AI-probing column(s)", n_named)
    return out


# ── Step 1: parse raw export CSV ─────────────────────────────────────────────

def _find_header_idx(lines: list) -> int:
    """Trả về số dòng (đánh từ 0) của dòng header cột.

    Dòng header là dòng đầu tiên có field CSV đầu tiên là ``'Approve'`` — cột mở đầu
    chuẩn trong file data_export.csv của QMe. Không tìm thấy → log warning và fallback
    về index 6 (giá trị mặc định đã biết).

    Parameters
    ----------
    lines : list
        Các dòng của file CSV (đã ``splitlines()``).

    Returns
    -------
    int
    """
    for i, line in enumerate(lines):
        if not line.strip():
            continue
        first_field = next(_csv.reader(_io.StringIO(line)))[0]
        if first_field.strip() == "Approve":
            return i
    logger.warning("_find_header_idx: 'Approve' column not found — falling back to index 6")
    return 6


def _find_first_data_idx(lines: list, header: list, header_idx: int) -> int:
    """Trả về số dòng (đánh từ 0) của dòng data thật đầu tiên.

    Dùng cột ``'ID'`` (task ID của QMe, VD ``'723380_2999352'``) làm tín hiệu nhận diện
    — cột này luôn khác rỗng ở dòng data và luôn rỗng ở các dòng chú thích / sub-header.
    Chỉ quét tối đa 30 dòng sau header.

    Nhờ vậy parser chịu được cả 2 định dạng export từ ``FetchStep``:
    * field ``csv``  → CSV gốc đầy đủ, có dòng trống xen giữa các dòng
    * field ``rows`` → list chuỗi nối bằng ``\\n`` (không có dòng trống)

    Fallback về ``header_idx + 6`` (kèm warning) nếu không có cột ``'ID'`` hoặc không
    tìm thấy dòng data trong 30 dòng.

    Parameters
    ----------
    lines : list
        Các dòng của file CSV.
    header : list
        Dòng header (đã tách cột) — để tìm vị trí cột ``'ID'``.
    header_idx : int
        Số dòng của header (từ ``_find_header_idx``).

    Returns
    -------
    int
    """
    try:
        id_col = next(i for i, h in enumerate(header) if h.strip() == "ID")
    except StopIteration:
        logger.warning("_find_first_data_idx: 'ID' column not found — falling back to header+6")
        return header_idx + 6

    for i in range(header_idx + 1, min(header_idx + 30, len(lines))):
        line = lines[i]
        if not line.strip():
            continue
        row = next(_csv.reader(_io.StringIO(line)))
        if id_col < len(row) and row[id_col].strip():
            return i

    logger.warning("_find_first_data_idx: no data row found within 30 lines — falling back to header+6")
    return header_idx + 6


def parse_export_csv(data_export: pathlib.Path) -> "pd.DataFrame":
    """Parse *data_export.csv* (từ ``prepare_survey_data_file``) thành DataFrame sạch.

    Hàm công khai, được CLI (``surveyflow/cli.py``, dùng bởi ``run_pipeline.py`` /
    ``surveyflow-run``) hoặc code inline (VD ``main.py``) gọi trước khi đưa
    ``export_df`` vào ``PipelineConfig`` (IngestionStep yêu cầu DataFrame, không nhận
    đường dẫn).

    Xử lý 2 định dạng response từ ``FetchStep._read_all_chunks``:

    * **field csv** (local / full export): CSV gốc của QMe, có dòng trống giữa mọi dòng.
      Header ở offset cố định; các dòng chú thích theo sau xen kẽ dòng trống.

    * **field rows** (production): list chuỗi nối bằng ``\\n`` — không có dòng trống.
      Vẫn có các dòng chú thích nhưng nằm liền nhau.

    Cả 2 đều được xử lý bằng cách tự dò dòng header (``_find_header_idx``) và dòng data
    đầu tiên (``_find_first_data_idx``). Sau đó vá header multiplenumber
    (``_patch_multiplenumber_headers``) và đặt tên cột FT reply / AI-probing
    (``_name_reply_probing_columns``). Dòng data ngắn hơn header được pad ``""``, dài hơn
    bị cắt. Lưu ý: dòng header được tách bằng ``split(",")`` thô (không qua csv reader),
    còn dòng data đọc bằng csv reader. File đọc với encoding ``utf-8-sig``.

    Parameters
    ----------
    data_export : pathlib.Path
        Đường dẫn file data_export.csv (thường ở ``output/SURVEY_NAME/mcp/``).

    Returns
    -------
    pd.DataFrame
        Mọi giá trị dạng chuỗi, cột = header đã vá (có thể có cột tên rỗng).
    """
    import pandas as pd

    with open(data_export, encoding="utf-8-sig") as f:
        lines = f.read().splitlines()

    HEADER_IDX = _find_header_idx(lines)

    # Parse header before computing SUB_LABEL_IDX / FIRST_DATA_IDX so both
    # helpers can reference the column list.
    raw_header = lines[HEADER_IDX].split(",")

    # Sub-label row: scan the 10 lines after the header for the first non-blank
    # line that contains Q{n}_{k} sub-labels (used for multiplenumber detection).
    sub_labels: list = []
    for i in range(HEADER_IDX + 1, min(HEADER_IDX + 10, len(lines))):
        line = lines[i]
        if not line.strip():
            continue
        fields = line.split(",")
        if any(_SUB_IDX_RE.match(f.strip()) for f in fields if f.strip()):
            sub_labels = fields
            break

    header         = _patch_multiplenumber_headers(raw_header, sub_labels)
    FIRST_DATA_IDX = _find_first_data_idx(lines, raw_header, HEADER_IDX)

    # Annotation rows between header and data (1 or 2 rows depending on the
    # export: "Reply 1 - …" sub-labels and/or "Content"/"Initial comment" kinds).
    annot = [next(_csv.reader(_io.StringIO(l)), []) for l in lines[HEADER_IDX + 1:FIRST_DATA_IDX]
             if l.strip()]
    if annot:
        header = _name_reply_probing_columns(raw_header, header, annot)

    logger.debug(
        "parse_export_csv: header=%d  first_data=%d  cols=%d",
        HEADER_IDX, FIRST_DATA_IDX, len(header),
    )

    data_rows = []
    for line in lines[FIRST_DATA_IDX:]:
        if not line.strip():
            continue
        row = next(_csv.reader(_io.StringIO(line)))
        if len(row) < len(header):
            row += [""] * (len(header) - len(row))
        data_rows.append(row[:len(header)])

    return pd.DataFrame(data_rows, columns=header)


# ── Step 2: convert export columns → rawdata layout ─────────────────────────

def convert_export_to_rawdata(
    df: "pd.DataFrame",
    data_dir: pathlib.Path,
) -> "pd.DataFrame":
    """Map các cột data_export → rawdata.csv tương thích với table step.

    Được ``IngestionStep._run_export`` gọi sau ``patch_metadata`` (đọc
    ``data_dir/metadata.json`` đã ghi sẵn để lấy danh sách label; không có file → không
    giữ cột câu hỏi nào).

    Các bước: đổi tên cột hệ thống (``ID`` → ``task_id``, ``Date`` → ``date_time``,
    ``"Login ID"`` → ``login_id``, ``"Task duration"`` → ``task_duration``); bỏ dòng có
    ``Reject`` = ``x``; suy ra ``profile_status`` (``Approve`` = ``x`` → ``"approved"``,
    còn lại → ``"pending"``); giữ cột hệ thống + cột câu hỏi khớp label metadata.

    Thứ tự cột đầu ra::

        task_id  profile_status  login_id  date_time  task_duration
        <các cột câu hỏi — chỉ những cột khớp label trong metadata.json>

    Cột thông tin cá nhân (xem ``PERSONAL_COLS``) luôn bị loại. Dùng cơ chế khớp
    *longest-label-wins* để label cha (VD ``Usagerate_Catfoodtypes``) không nhận nhầm
    cột của label con (``Usagerate_Catfoodtypes_Amount_*``); cột hệ thống không bao giờ
    được khớp làm cột câu hỏi.

    Mã hoá trước khi trả về (in-place trên bản copy):
    - MA / từng row của Matrix_MA: mã hoá nhị phân — dòng toàn null giữ NaN (câu bị
      skip); dòng có trả lời thì lựa chọn không chọn được điền 0.
    - multiplenumber: bỏ ``%`` và khoảng trắng rồi ép sang số.

    Parameters
    ----------
    df : pd.DataFrame
        Kết quả ``parse_export_csv`` (không bị sửa, hàm làm việc trên bản copy).
    data_dir : pathlib.Path
        Thư mục chứa ``metadata.json``.

    Returns
    -------
    pd.DataFrame
        DataFrame rawdata (chưa lọc profile_status, chưa recode area).
    """
    import pandas as pd

    df = df.copy()

    # Rename system columns
    rename_map: dict[str, str] = {}
    if "ID"   in df.columns: rename_map["ID"]   = "task_id"
    if "Date" in df.columns: rename_map["Date"] = "date_time"
    if '"Login ID"' in df.columns: rename_map['"Login ID"'] = "login_id"
    if '"Task duration"' in df.columns: rename_map['"Task duration"'] = "task_duration"

    df = df.rename(columns=rename_map)

    # Filter out rejected rows
    if "Reject" in df.columns:
        before = len(df)
        df = df[df["Reject"].str.strip().str.lower() != "x"].reset_index(drop=True)
        removed = before - len(df)
        if removed:
            logger.info("[convert] filtered out %d rejected row(s)", removed)

    # Derive profile_status: approved if Approve=x, else pending
    def _status(row) -> str:
        """Trả ``"approved"`` nếu cột ``Approve`` của *row* là ``x``, ngược lại ``"pending"``."""
        if str(row.get("Approve", "")).strip().lower() == "x":
            return "approved"
        return "pending"

    # astype(object) ensures string dtype even when df has 0 rows —
    # pandas.apply() on an empty DataFrame defaults to float64.
    df["profile_status"] = df.apply(_status, axis=1).astype(object)

    # Load question labels from metadata.json
    meta_path = data_dir / "metadata.json"
    question_labels: list[str] = []
    meta: dict = {}
    if meta_path.exists():
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        for q in meta.get("questions", {}).values():
            lbl = q.get("label", "").strip()
            if lbl:
                question_labels.append(lbl)

    # System columns must never be matched as question columns.
    # Define them first so the col_to_lbl loop can skip them explicitly.
    SYSTEM_KEEP = ["task_id", "profile_status", "login_id", "date_time", "task_duration"]
    _system_set = set(SYSTEM_KEEP)

    # Longest-label-wins: each export column → best matching question label.
    # Skip system columns so a question label that is a prefix of e.g.
    # "profile_status" (e.g. label="profile") cannot claim that column.
    col_to_lbl: dict[str, str] = {}
    for col in df.columns:
        if col in _system_set:
            continue
        best_lbl, best_len = "", -1
        for lbl in question_labels:
            if (col == lbl or col.startswith(lbl + "_")) and len(lbl) > best_len:
                best_lbl, best_len = lbl, len(lbl)
        if best_lbl:
            col_to_lbl[col] = best_lbl

    question_cols = [
        col for col in df.columns
        if col_to_lbl.get(col) and col not in PERSONAL_COLS
    ]

    system_cols = [c for c in SYSTEM_KEEP if c in df.columns]

    final_cols = system_cols + [c for c in question_cols if c not in system_cols]
    logger.info(
        "[convert] keeping %d system + %d question cols (from %d export cols)",
        len(system_cols), len(question_cols), len(df.columns),
    )
    df = df[final_cols]

    # Binary-MA encoding (null→0 for answered rows; all-null stays NaN)
    # _system_set guard is redundant with col_to_lbl fix above but kept as a
    # belt-and-suspenders safety net so system columns can NEVER be encoded.
    for q in meta.get("questions", {}).values():
        lbl   = q.get("label", "")
        atype = q.get("answer_type", "")
        if atype == "MA":
            group = [c for c in df.columns
                     if col_to_lbl.get(c) == lbl and not is_other_col(c, lbl)
                     and c not in _system_set]
            if group:
                _encode_ma_group(df, group)
        elif atype == "Matrix_MA":
            q_cols = [c for c in df.columns
                      if col_to_lbl.get(c) == lbl and not is_other_col(c, lbl)
                      and c not in _system_set]
            row_groups: dict[int, list] = {}
            for c in q_cols:
                rn = row_num_from_col(c, lbl)
                if rn is not None:
                    row_groups.setdefault(rn, []).append(c)
            for row_cols in row_groups.values():
                _encode_ma_group(df, row_cols)
        elif atype == "multiplenumber":
            group = [c for c in df.columns
                     if col_to_lbl.get(c) == lbl and not is_other_col(c, lbl)
                     and c not in _system_set]
            for col in group:
                import pandas as _pd
                df[col] = (
                    df[col].astype(str)
                    .str.replace(r"[%\s]", "", regex=True)
                    .replace("", None)
                    .pipe(_pd.to_numeric, errors="coerce")
                )

    return df


# ── Step 3b: patch metadata.json ─────────────────────────────────────────────

_SYSTEM_ENTRIES: dict[str, dict] = {
    "profile_status": {
        "label": "profile_status",
        "answer_type": "system",
        "question_i18n": {"en": "Profile Status", "vi": "Trạng thái"},
    },
    "login_id": {
        "label": "login_id",
        "answer_type": "system",
        "question_i18n": {"en": "Login ID", "vi": "Login ID"},
    },
    "date_time": {
        "label": "date_time",
        "answer_type": "system",
        "question_i18n": {"en": "Date Time", "vi": "Ngày giờ"},
    },
    "task_duration": {
        "label": "task_duration",
        "answer_type": "system",
        "question_i18n": {"en": "Task Duration", "vi": "Thời lượng"},
    },
}


def patch_metadata(meta_path: pathlib.Path, metadata: dict) -> dict:
    """Thêm ``system_columns``, bỏ câu thông tin cá nhân, sắp xếp lại thứ tự key.

    Được ``IngestionStep._run_export`` gọi ngay sau ``parse_metadata``. ``system_columns``
    được bổ sung các entry ``profile_status``/``login_id``/``date_time``/``task_duration``
    (giữ entry đã có). Câu có ``label`` thuộc ``PERSONAL_COLS`` bị xoá. Thứ tự key: các
    field header → ``system_columns`` → ``questions``.

    Ghi metadata đã cập nhật đè lên *meta_path* và trả về dict đó.

    Parameters
    ----------
    meta_path : pathlib.Path
        Đường dẫn metadata.json để ghi đè.
    metadata : dict
        Metadata từ ``parse_metadata`` (không bị sửa trực tiếp).

    Returns
    -------
    dict
        Metadata mới đã sắp xếp.
    """
    merged_sys = {**metadata.get("system_columns", {})}
    merged_sys.update({k: v for k, v in _SYSTEM_ENTRIES.items() if k not in merged_sys})

    questions_raw   = metadata.get("questions", {})
    questions_clean = {
        qid: q for qid, q in questions_raw.items()
        if q.get("label", "") not in PERSONAL_COLS
    }

    # Rebuild with explicit key order: all header fields → system_columns → questions
    header_keys  = [k for k in metadata if k not in ("system_columns", "questions")]
    ordered_meta: dict = {k: metadata[k] for k in header_keys}
    ordered_meta["system_columns"] = merged_sys
    ordered_meta["questions"]      = questions_clean

    meta_path.write_text(
        json.dumps(ordered_meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    removed = [q["label"] for q in questions_raw.values()
               if q.get("label", "") in PERSONAL_COLS]
    if removed:
        logger.info("patch_metadata: removed personal questions %s", removed)
    return ordered_meta


# ── Step 4b: recode area questions ───────────────────────────────────────────

def recode_area_questions(
    df: "pd.DataFrame",
    meta: dict,
    meta_path: pathlib.Path,
) -> None:
    """Recode in-place các cột ``synthetic_type='area'``; cập nhật ``choices_i18n``.

    Được ``IngestionStep._run_export`` gọi sau khi lọc profile_status, trước khi lưu
    rawdata.csv.

    Quy tắc:
    - Giá trị text được so (không phân biệt hoa/thường) với _AREA_ALIASES (danh sách 63
      tỉnh QMe). Dạng ``"Quận; Tỉnh"`` (câu chọn tới cấp quận/huyện) được tra theo
      phần tỉnh sau dấu ``;``.
    - Tỉnh nhận dạng được → mã QMe tương ứng (10–71, 2109).
    - Text không nhận dạng được → tự gán code từ 9000 trở lên (theo thứ tự chữ cái, để
      ổn định giữa các lần ingest), thêm vào ``choices_i18n`` với nhãn là text gốc, kèm
      warning — không bao giờ để mất câu trả lời thành ô trống.
    - Giá trị đã là số → giữ nguyên (thêm vào choices nếu code chưa có).
    - Toàn bộ 63 tỉnh gốc luôn có trong choices_i18n (từ AREA_BASE_CHOICES).
    Chỉ ghi metadata đã cập nhật vào *meta_path* khi có ít nhất 1 cột được recode.

    Parameters
    ----------
    df : pd.DataFrame
        DataFrame rawdata, bị sửa in-place (cột tên = ``label`` của câu area).
    meta : dict
        Metadata, ``choices_i18n`` của câu area bị sửa in-place.
    meta_path : pathlib.Path
        Đường dẫn metadata.json để ghi đè.

    Returns
    -------
    None
    """
    # Lazy imports to avoid circular dependency
    from surveyflow.steps.ingestion.data_parser import _area_alias_code
    from surveyflow.steps.ingestion.metadata_parser import AREA_BASE_CHOICES
    import copy as _copy

    changed = False

    for q in meta.get("questions", {}).values():
        if q.get("synthetic_type") != "area":
            continue
        lbl = q.get("label", "")
        if lbl not in df.columns:
            continue

        new_choices: dict = _copy.deepcopy(AREA_BASE_CHOICES)
        recode_map:  dict = {}
        unknown:     dict = {}            # lower-case text → original text

        for val in df[lbl].dropna().unique():
            val_str = str(val).strip()

            # Already a numeric code → keep as-is
            try:
                code = int(float(val_str))
                recode_map[val] = code
                if str(code) not in new_choices:
                    new_choices[str(code)] = {"vi": val_str, "en": val_str}
                continue
            except (ValueError, TypeError):
                pass

            # Text → lookup in alias table (case-insensitive)
            tl = val_str.lower()
            code = _area_alias_code(val_str)
            if code is not None:
                recode_map[val] = code
            elif val_str:
                unknown.setdefault(tl, []).append(val)

        # Unknown province text → codes 9000+ (sorted, so re-ingesting the same
        # data gives the same codes); never mapped to NaN.
        next_code = 9000
        for tl in sorted(unknown):
            while str(next_code) in new_choices:
                next_code += 1
            originals = unknown[tl]
            text = str(originals[0]).strip()
            new_choices[str(next_code)] = {"vi": text, "en": text}
            for v in originals:
                recode_map[v] = next_code
            logger.warning("  [area recode] %s: unknown province '%s' → code %d",
                           lbl, text, next_code)
            next_code += 1

        if recode_map:
            df[lbl] = df[lbl].map(recode_map)
            q["choices_i18n"] = new_choices
            changed = True
            logger.info("  [area recode] %s: %d value(s) recoded", lbl, len(recode_map))

    if changed:
        meta_path.write_text(
            json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
        )


# ── Step 5: annotate metadata with rawdata_columns ───────────────────────────

def annotate_rawdata_columns(
    meta_path: pathlib.Path,
    rawdata_csv: pathlib.Path,
) -> None:
    """Thêm ``rawdata_columns`` / ``rawdata_other_columns`` cho từng câu trong metadata.

    Được ``IngestionStep._run_export`` gọi sau khi lưu rawdata.csv, trước
    ``rename_matrix_columns``. Mỗi cột rawdata được gán cho label khớp dài nhất
    (longest-label-wins); cột other xác định bằng ``is_other_col``.

    Ngoài ra:
    - Sửa key của ``children`` và ``sub_questions`` sang dạng theo label
      (``Check_Br_r1``), kèm ``rawdata_columns`` (và ``rawdata_other_columns`` nếu có)
      cho từng sub-question (gom theo ``row_index``).
    - Tỉa ``other_choice_codes``: bỏ các code không có cột ``{label}..._o{code}`` tương
      ứng trong rawdata.csv.

    Ghi đè *meta_path* in-place.

    Parameters
    ----------
    meta_path : pathlib.Path
        Đường dẫn metadata.json (đọc rồi ghi đè).
    rawdata_csv : pathlib.Path
        Đường dẫn rawdata.csv (chỉ đọc dòng header, encoding ``utf-8-sig``).

    Returns
    -------
    None
    """
    with open(rawdata_csv, encoding="utf-8-sig") as fh:
        rawdata_col_list: list[str] = next(_csv.reader(fh))
    rawdata_col_set = set(rawdata_col_list)

    meta = json.loads(meta_path.read_text(encoding="utf-8"))

    # Longest-label-wins: col → best matching question label
    all_labels = {q.get("label", "") for q in meta["questions"].values() if q.get("label")}
    col_to_best: dict[str, str] = {}
    for col in rawdata_col_list:
        best_lbl, best_len = "", -1
        for lbl in all_labels:
            if (col == lbl or col.startswith(lbl + "_")) and len(lbl) > best_len:
                best_lbl, best_len = lbl, len(lbl)
        if best_lbl:
            col_to_best[col] = best_lbl

    pruned_count = 0

    for q in meta.get("questions", {}).values():
        lbl = q.get("label", "")
        if not lbl:
            continue

        all_cols = [c for c in rawdata_col_list if col_to_best.get(c) == lbl]
        regular  = [c for c in all_cols if not is_other_col(c, lbl)]
        other    = [c for c in all_cols if     is_other_col(c, lbl)]

        q["rawdata_columns"] = regular
        if other:
            q["rawdata_other_columns"] = other
        elif "rawdata_other_columns" in q:
            del q["rawdata_other_columns"]

        # Prune other_choice_codes: keep only codes with a matching _o{code} column
        orig_codes = q.get("other_choice_codes", [])
        if orig_codes:
            pat_base = re.escape(lbl)
            valid = [
                c for c in orig_codes
                if any(
                    re.match(pat_base + r".*_o" + re.escape(str(c)) + r"$", col)
                    for col in rawdata_col_set
                )
            ]
            if len(valid) != len(orig_codes):
                q["other_choice_codes"] = valid
                pruned_count += 1

        if "rawdata_other_columns" in q and not q["rawdata_other_columns"]:
            del q["rawdata_other_columns"]

        # Fix children / sub_questions keys → label-based format + rawdata_columns
        sub_qs = q.get("sub_questions", {})
        if not sub_qs:
            continue

        parent_regular  = q.get("rawdata_columns", [])
        parent_other    = q.get("rawdata_other_columns", [])
        all_parent_cols = parent_regular + parent_other

        new_sub_qs: dict  = {}
        new_children: list = []

        for sq in sub_qs.values():
            sq_lbl  = sq.get("label", "")
            row_idx = sq.get("row_index")
            new_key = sq_lbl or list(sub_qs.keys())[list(sub_qs.values()).index(sq)]

            if row_idx is not None:
                rn     = int(row_idx)
                sq_all = [c for c in all_parent_cols if row_num_from_col(c, lbl) == rn]
                sq_reg = [c for c in sq_all if not is_other_col(c, lbl)]
                sq_oth = [c for c in sq_all if     is_other_col(c, lbl)]
                sq["rawdata_columns"] = sq_reg
                if sq_oth:
                    sq["rawdata_other_columns"] = sq_oth
                elif "rawdata_other_columns" in sq:
                    del sq["rawdata_other_columns"]

            new_sub_qs[new_key] = sq
            new_children.append(new_key)

        q["children"]      = new_children
        q["sub_questions"] = new_sub_qs

    meta_path.write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    logger.info(
        "annotate_rawdata_columns: %d questions annotated, %d had other_choice_codes pruned",
        len(meta["questions"]), pruned_count,
    )


def rename_matrix_columns(
    meta_path: "str | Path",
    rawdata_path: "str | Path",
) -> int:
    """Đổi tên cột matrix trong rawdata từ dạng zero-padded sang dạng theo label.

    Ví dụ: ``A6_08`` → ``A6_r8``,  ``A6_08_o5`` → ``A6_r8_o5``,
    Matrix MA ``B1_01_1`` → ``B1_r1_1``. Tên mới = ``label`` của sub-question + phần hậu
    tố còn lại sau số row.

    Phải gọi **sau** ``annotate_rawdata_columns`` để ``rawdata_columns`` đã có sẵn trong
    metadata. Được ``IngestionStep._run_export`` gọi ở bước cuối. Ghi đè rawdata.csv
    (``utf-8-sig``) và cập nhật ``rawdata_columns``/``rawdata_other_columns`` (cấp câu
    cha lẫn sub-question) trong metadata.json. Không có gì để đổi → không ghi file nào.

    Parameters
    ----------
    meta_path : str | Path
        Đường dẫn metadata.json.
    rawdata_path : str | Path
        Đường dẫn rawdata.csv (đọc toàn bộ dưới dạng ``dtype=str``).

    Returns
    -------
    int
        Số cột đã đổi tên.
    """
    import pandas as _pd

    meta_path    = pathlib.Path(meta_path)
    rawdata_path = pathlib.Path(rawdata_path)

    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    df   = _pd.read_csv(rawdata_path, dtype=str)

    rename_map: dict[str, str] = {}   # old_col → new_col

    for q in meta.get("questions", {}).values():
        parent_label = q.get("label", "")
        sub_qs = q.get("sub_questions") or {}
        for sq in sub_qs.values():
            new_label = sq.get("label", "")
            if not new_label or not parent_label:
                continue

            # Regular rawdata columns.
            # Matrix SA: one col per row  → B1_01      → B1_r1
            # Matrix MA: many cols per row → B1_01_1   → B1_r1_1
            #                               B1_01_2   → B1_r1_2
            for old_col in sq.get("rawdata_columns") or []:
                if old_col not in df.columns:
                    continue
                # Strip parent prefix, extract the row-number portion, keep the rest
                after_parent = old_col[len(parent_label):]          # e.g. "_01_1" or "_01"
                m = re.match(r"_(\d+)", after_parent)
                col_suffix   = after_parent[len(m.group(0)):] if m else ""  # e.g. "_1" or ""
                new_col      = new_label + col_suffix               # e.g. "B1_r1_1" or "B1_r1"
                if old_col != new_col:
                    rename_map[old_col] = new_col

            # Other-text columns (e.g. B1_01_o5 → B1_r1_o5)
            for old_col in sq.get("rawdata_other_columns") or []:
                if old_col not in df.columns:
                    continue
                after_parent = old_col[len(parent_label):]
                m = re.match(r"_(\d+)", after_parent)
                col_suffix   = after_parent[len(m.group(0)):] if m else ""
                new_col      = new_label + col_suffix
                if old_col != new_col:
                    rename_map[old_col] = new_col

    if not rename_map:
        logger.info("rename_matrix_columns: nothing to rename")
        return 0

    df = df.rename(columns=rename_map)
    df.to_csv(rawdata_path, index=False, encoding="utf-8-sig")

    # Update rawdata_columns / rawdata_other_columns in metadata
    for q in meta.get("questions", {}).values():
        # Parent-level columns (used by validate_data_integrity)
        q["rawdata_columns"] = [
            rename_map.get(c, c) for c in (q.get("rawdata_columns") or [])
        ]
        if q.get("rawdata_other_columns"):
            q["rawdata_other_columns"] = [
                rename_map.get(c, c) for c in q["rawdata_other_columns"]
            ]
        # Sub-question level columns
        sub_qs = q.get("sub_questions") or {}
        for sq in sub_qs.values():
            sq["rawdata_columns"] = [
                rename_map.get(c, c) for c in (sq.get("rawdata_columns") or [])
            ]
            if sq.get("rawdata_other_columns"):
                sq["rawdata_other_columns"] = [
                    rename_map.get(c, c) for c in sq["rawdata_other_columns"]
                ]

    meta_path.write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    logger.info("rename_matrix_columns: renamed %d column(s)", len(rename_map))
    return len(rename_map)
