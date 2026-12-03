"""Parse các dòng trả lời QMe (row pages) thành record phẳng, rồi mã hoá câu trả lời thành code số.

Đây là đường ingestion **row-pages** (đường cũ, dùng response của get_survey_rows);
đường export chuẩn hiện nay nằm ở ``export_parser.py``. Luồng 3 bước:

1. ``parse_rows``           : các trang rows (dict JSON) → list record thô
   (mỗi respondent 1 dict, key nội bộ ``q{position}`` / ``q{pos}_r{row}`` / ``q{pos}_o{code}``).
2. ``encode_records``       : record thô → record đã mã hoá (SA → int, NUM → số,
   gender/area/personal-income dạng text → code).
3. ``records_to_dataframe`` : record → DataFrame có thứ tự cột chuẩn, cột câu hỏi được
   đổi tên theo ``label`` trong metadata.

Được ``IngestionStep._run_rows`` gọi.
"""

from __future__ import annotations

import logging
import re
from collections import defaultdict
from typing import Any

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────
# Step 1 – raw-text serialisers (row → str)
# ─────────────────────────────────────────────

def _fmt_text(answer: Any) -> str:
    """Chuyển câu trả lời scalar thành chuỗi đã strip; giá trị rỗng/falsy → ``""``.

    Parameters
    ----------
    answer : Any
        Giá trị ``answer`` của 1 câu trong row (text, số, None...).

    Returns
    -------
    str
    """
    return str(answer).strip() if answer else ""


def _fmt_multiplechoice(answer: Any) -> str:
    """Nối các ``answer_name`` của câu MA (multiplechoice) bằng dấu ``;``.

    Parameters
    ----------
    answer : Any
        List các dict có key ``answer_name``; nếu không phải list thì xử lý như text
        qua ``_fmt_text``.

    Returns
    -------
    str
        VD ``"1;3;5"``.
    """
    if not isinstance(answer, list):
        return _fmt_text(answer)
    return ";".join(a["answer_name"] for a in answer if a.get("answer_name"))


def _fmt_ranking(answer: Any) -> str:
    """Nối các ``answer_name`` của câu ranking bằng dấu ``;``, giữ thứ tự (rank 1 trước).

    Parameters
    ----------
    answer : Any
        List các dict có key ``answer_name`` theo thứ tự xếp hạng; không phải list →
        xử lý như text qua ``_fmt_text``.

    Returns
    -------
    str
        VD ``"2;1;3"``.
    """
    if not isinstance(answer, list):
        return _fmt_text(answer)
    return ";".join(a["answer_name"] for a in answer if a.get("answer_name"))


def _fmt_multiplenumber(answer: Any) -> str:
    """Định dạng câu multiplenumber thành ``answer1:num1|answer2:num2``.

    Parameters
    ----------
    answer : Any
        List các dict có ``answer_name`` và ``number``; không phải list → xử lý như
        text qua ``_fmt_text``.

    Returns
    -------
    str
    """
    if not isinstance(answer, list):
        return _fmt_text(answer)
    return "|".join(
        f"{i.get('answer_name','')}:{i.get('number','')}"
        for i in answer
    )


def _fmt_photo(rq: dict) -> str:
    """Nối danh sách URL ảnh (``rq["images"]``) của câu photo bằng dấu ``;``.

    Parameters
    ----------
    rq : dict
        Entry câu hỏi trong row (``row["questions"][i]``).

    Returns
    -------
    str
    """
    return ";".join(rq.get("images", []))


def _fmt_location(loc: Any) -> str:
    """Chuyển toạ độ ``[lat, lon]`` thành chuỗi ``'lat,lon'``.

    Hiện không được formatter nào trong module gọi (giữ lại làm helper).

    Parameters
    ----------
    loc : Any
        List/tuple 2 phần tử ``[lat, lon]``; giá trị khác → chuỗi đã strip,
        falsy → ``""``.

    Returns
    -------
    str
    """
    if isinstance(loc, (list, tuple)) and len(loc) == 2:
        return f"{loc[0]},{loc[1]}"
    return str(loc).strip() if loc else ""


_SCALAR_ROW_TYPES = {
    "user-name", "user-phone", "freetext", "singlechoice",
    "date", "area", "singlenumber", "reward",
    "gender", "personal-income",   # special types — answer is text, recoded later
}

# Integer type codes that indicate a matrix question in format=code row data
_MATRIX_ROW_TYPES = {4, 5, 28, 29}

_ROW_TYPE_FORMATTERS = {
    "multiplechoice":  _fmt_multiplechoice,
    "ranking":         _fmt_ranking,
    "multiplenumber":  _fmt_multiplenumber,
}


def _raw_answer(rq: dict) -> str:
    """Serialize câu trả lời của 1 câu (không phải matrix) thành chuỗi thô theo ``type``.

    ``photo`` → ``_fmt_photo``; các type scalar (``_SCALAR_ROW_TYPES``) → ``_fmt_text``;
    ``multiplechoice``/``ranking``/``multiplenumber`` → formatter tương ứng; type khác →
    ``_fmt_text``. Được ``_parse_single_row`` gọi.

    Parameters
    ----------
    rq : dict
        Entry câu hỏi trong row, có ``type`` và ``answer``.

    Returns
    -------
    str
    """
    rtype = rq.get("type", "")
    if rtype == "photo":
        return _fmt_photo(rq)
    if rtype in _SCALAR_ROW_TYPES:
        return _fmt_text(rq.get("answer", ""))
    fmt = _ROW_TYPE_FORMATTERS.get(rtype)
    if fmt:
        return fmt(rq.get("answer", ""))
    return _fmt_text(rq.get("answer", ""))


# ─────────────────────────────────────────────
# Question map
# ─────────────────────────────────────────────

def build_question_id_map(definition_questions: list[dict]) -> dict[int, int]:
    """Dựng map ``question_id → position`` từ danh sách câu hỏi của definition.

    Được ``parse_rows`` gọi để tìm vị trí (``q{pos}``) của từng câu trong row.

    Parameters
    ----------
    definition_questions : list[dict]
        ``definition["questions"]``; câu nào không có ``question_id`` bị bỏ qua.

    Returns
    -------
    dict[int, int]
    """
    return {q["question_id"]: q["position"] for q in definition_questions if "question_id" in q}


def _get_other_col_code(
    raw_ans: Any,
    other_codes: list[str],
) -> str | None:
    """Xác định code lựa chọn "other" dùng để đặt tên cột other_text (``q{pos}_o{code}``).

    Được ``_parse_single_row`` gọi khi câu có ``other_text`` dạng 1 chuỗi.

    - SA (answer scalar số): chính giá trị answer LÀ code đã chọn.
    - MA dạng chuỗi ``;`` (VD ``"1;5;11"``): tách và tìm code khớp ``other_codes``.
    - MA dạng list: tìm code đã chọn (``answer_name`` hoặc ``answer_id``) nằm trong
      ``other_codes``.
    - Không tìm thấy khớp → fallback về ``other_codes[0]``.

    Parameters
    ----------
    raw_ans : Any
        Giá trị ``answer`` gốc của câu (int/float, str hoặc list dict).
    other_codes : list[str]
        Các code "other" của câu (từ ``other_choice_codes`` trong metadata).

    Returns
    -------
    str | None
        Chuỗi code (VD ``"9"``), hoặc ``None`` khi ``other_codes`` rỗng (không xác định
        được).
    """
    if not other_codes:
        return None
    if isinstance(raw_ans, (int, float)):
        code = str(int(raw_ans))
        return code if code in other_codes else other_codes[0]
    if isinstance(raw_ans, str):
        # format=code MA: semicolon-separated codes e.g. "1;5;11"
        for part in raw_ans.split(";"):
            code = part.strip()
            if code in other_codes:
                return code
        return other_codes[0]   # fallback
    if isinstance(raw_ans, list):
        # format=code MA: items are dicts with "answer_name" = code string
        for item in raw_ans:
            code = str(item.get("answer_name") or item.get("answer_id") or "").strip()
            if code in other_codes:
                return code
        return other_codes[0]   # fallback: first detected other code
    return other_codes[0] if other_codes else None


# ─────────────────────────────────────────────
# Step 1 – parse rows → raw-text records
# ─────────────────────────────────────────────

_ROW_META = (
    "task_id", "date_time", "Key_in_date", "lastmodified_date",
    "profile_status",
)


def _parse_single_row(
    row: dict,
    question_id_map: dict[int, int],
    other_codes_map: dict[int, list[str]] | None = None,
) -> dict:
    """Chuyển 1 row (1 respondent) thành 1 record phẳng với key nội bộ.

    Được ``parse_rows`` gọi cho từng row. Record gồm 5 cột meta (``task_id``,
    ``date_time``, ``Key_in_date``, ``lastmodified_date``, ``profile_status``) cộng:

    - Câu thường: ``q{pos}`` = chuỗi thô từ ``_raw_answer``; other_text →
      ``q{pos}_o{code}`` (nếu ``other_text`` là list và có ``other_codes`` thì ghép
      lần lượt với các code other được chọn theo thứ tự answer), fallback
      ``q{pos}_other`` khi không xác định được code.
    - Câu matrix (type int thuộc ``_MATRIX_ROW_TYPES`` = {4, 5, 28, 29}, format=code trả
      ``{"row": int, "col": int}``): bung thành ``q{pos}_r{row}`` = các col nối ``;``.
      other_text từng ô (format mới, nằm trong từng answer item) → ``q{pos}_r{r}_o{c}``;
      other_text cấp câu (format cũ ``rq["other_text"]``) → gán cho row đầu tiên chọn
      cột "other", không xác định được row → ``q{pos}_other``.

    Câu có ``question_id`` không có trong definition bị log warning và bỏ qua; position
    trùng chỉ lấy lần xuất hiện đầu.

    Parameters
    ----------
    row : dict
        1 phần tử của ``page["rows"]``.
    question_id_map : dict[int, int]
        Map ``question_id → position`` (từ ``build_question_id_map``).
    other_codes_map : dict[int, list[str]] | None, default None
        Map ``{question_id: [other_choice_code, ...]}`` để đặt tên cột other_text.

    Returns
    -------
    dict
        Record thô của respondent.
    """
    record: dict[str, Any] = {
        "task_id":           row.get("task_id", ""),
        "date_time":         row.get("date_time", ""),
        "Key_in_date":       row.get("Key_in_date", ""),
        "lastmodified_date": row.get("lastmodified_date", ""),
        "profile_status":    row.get("profile_status", ""),
    }
    used_pos: set[int] = set()
    for rq in row.get("questions", []):
        # ── resolve position by question_id ───────────────────────────────────
        qid = rq.get("question_id")
        pos: int | None = question_id_map.get(qid) if qid else None

        if pos is None:
            if qid:
                logger.warning("question_id=%s not found in definition — skipped", qid)
            continue

        if pos in used_pos:
            continue
        used_pos.add(pos)

        # ── matrix: expand to q{pos}_r{row} sub-columns ──────────────────────
        # format=code returns {"row": int, "col": int}
        rtype_int = rq.get("type")
        if rtype_int in _MATRIX_ROW_TYPES:
            answer_raw = rq.get("answer")
            row_cols: dict[str, list[str]] = defaultdict(list)
            # Per-cell other_text: some matrix questions embed other_text directly
            # inside each answer item as {"row": r, "col": c, "other_text": "..."}
            # rather than at the top-level rq["other_text"] field.
            cell_others: dict[tuple[str, str], str] = {}
            if isinstance(answer_raw, list):
                for item in answer_raw:
                    r = str(item.get("row") or item.get("vertical_answer", "")).strip()
                    c = str(item.get("col") or item.get("horizontal_answer", "")).strip()
                    if r and c:
                        row_cols[r].append(c)
                        ot_cell = str(item.get("other_text") or "").strip()
                        if ot_cell:
                            cell_others[(r, c)] = ot_cell
                for row_code, col_codes in row_cols.items():
                    record[f"q{pos}_r{row_code}"] = ";".join(col_codes)
            # Write per-cell other_text (new format: other_text inside answer items)
            for (r, c), ot_val in cell_others.items():
                record[f"q{pos}_r{r}_o{c}"] = ot_val

            # ── matrix other_text (legacy format: top-level rq["other_text"]) ──
            _ot = rq.get("other_text") or ""
            other = (";".join(_ot) if isinstance(_ot, list) else _ot).strip()
            if other and row_cols:
                q_other_codes = (other_codes_map or {}).get(qid, [])
                # Find rows that selected an "other" column code
                other_rows = [
                    (rc, next(c for c in cols if c in q_other_codes))
                    for rc, cols in row_cols.items()
                    if any(c in q_other_codes for c in cols)
                ]
                if other_rows:
                    row_code, other_code = other_rows[0]
                    record[f"q{pos}_r{row_code}_o{other_code}"] = other
                else:
                    record[f"q{pos}_other"] = other   # fallback: can't determine row
            continue

        # ── all other types ───────────────────────────────────────────────────
        answer = _raw_answer(rq)
        record[f"q{pos}"] = answer

        # ── other_text ────────────────────────────────────────────────────────
        _ot = rq.get("other_text") or ""
        q_other_codes = (other_codes_map or {}).get(qid, [])

        if isinstance(_ot, list) and _ot and q_other_codes:
            # Multiple other texts — zip with selected other codes (in answer order)
            raw_ans_str = str(rq.get("answer") or "")
            selected_others = [c for c in raw_ans_str.split(";") if c.strip() in q_other_codes]
            for i, code in enumerate(selected_others):
                val = str(_ot[i]).strip() if i < len(_ot) else ""
                if val:
                    record[f"q{pos}_o{code}"] = val
        else:
            other = (";".join(str(x) for x in _ot) if isinstance(_ot, list) else str(_ot)).strip()
            if other:
                code = _get_other_col_code(rq.get("answer"), q_other_codes)
                col_name = f"q{pos}_o{code}" if code else f"q{pos}_other"
                record[col_name] = other

    return record


def parse_rows(
    rows_pages: list[dict],
    definition: dict,
    profile_status: list[str] | None = None,
    other_codes_map: dict[int, list[str]] | None = None,
) -> list[dict]:
    """Trả về danh sách record thô (mỗi respondent 1 record) từ các trang rows.

    Bước 1 của đường row-pages, được ``IngestionStep._run_rows`` gọi. Lọc theo
    ``profile_status`` (không phân biệt hoa/thường) rồi gọi ``_parse_single_row``.

    Parameters
    ----------
    rows_pages : list[dict]
        Các response thô của get_survey_rows, mỗi trang có key ``rows``.
    definition : dict
        Response get_survey_definition; dùng ``definition["questions"]`` để map
        ``question_id → position``.
    profile_status : list[str] | None, default None
        Whitelist các trạng thái được giữ. ``None`` → mặc định
        ``["approved", "pending"]``. Truyền list rỗng ``[]`` để giữ tất cả
        trạng thái.
    other_codes_map : dict[int, list[str]] | None, default None
        Map ``{question_id: [other_choice_code, ...]}``, dùng để đặt tên cột other_text
        dạng ``q{pos}_o{code}``. Do caller (IngestionStep) dựng từ metadata.

    Returns
    -------
    list[dict]
        Danh sách record thô.
    """
    if profile_status is None:
        profile_status = ["approved", "pending"]

    allowed         = {s.lower() for s in profile_status} if profile_status else None
    def_questions   = definition.get("questions", [])
    question_id_map = build_question_id_map(def_questions)

    records = []
    for page in rows_pages:
        for row in page.get("rows", []):
            if allowed and row.get("profile_status", "").lower() not in allowed:
                continue
            records.append(_parse_single_row(row, question_id_map, other_codes_map))
    return records


# ─────────────────────────────────────────────
# Step 2 – encode answers → numeric codes
# ─────────────────────────────────────────────

from surveyflow.steps.ingestion.metadata_parser import CODEABLE_TYPES, AREA_BASE_CHOICES


def _parse_number(value: Any) -> int | float | str:
    """Parse chuỗi số có định dạng: ``'1,200,000'`` → 1200000, ``'32'`` → 32.

    Bỏ dấu phẩy và khoảng trắng rồi thử ``int`` → ``float``. Được ``encode_records``
    dùng cho câu NUM.

    Parameters
    ----------
    value : Any
        Giá trị thô.

    Returns
    -------
    int | float | str
        Số đã parse; ``""`` nếu ``value`` là None/rỗng; chuỗi gốc đã strip nếu không
        parse được.
    """
    if value is None or value == "":
        return ""
    s = str(value).replace(",", "").replace(" ", "").strip()
    try:
        return int(s)
    except ValueError:
        pass
    try:
        return float(s)
    except ValueError:
        return str(value).strip()


# ── Old-API helpers (used when definition has no `choices`) ───────────────────

def build_encoding_map(
    raw_records: list[dict],
    metadata: dict,
) -> dict[str, dict[str, int]]:
    """Deprecated — chỉ giữ để tương thích ngược; luôn trả về dict rỗng.

    Parameters
    ----------
    raw_records : list[dict]
        Không dùng.
    metadata : dict
        Không dùng.

    Returns
    -------
    dict[str, dict[str, int]]
        Luôn là ``{}``.
    """
    return {}


def enrich_metadata_values(
    metadata: dict,
    encoding_map: dict[str, dict[str, int]],
) -> None:
    """Deprecated — chỉ giữ để tương thích ngược; không làm gì (no-op).

    Parameters
    ----------
    metadata : dict
        Không dùng.
    encoding_map : dict[str, dict[str, int]]
        Không dùng.

    Returns
    -------
    None
    """
    pass


# ── encode_records ────────────────────────────────────────────────────────────

# ── normalised city/province aliases for area recoding (QMe code list) ────────
_AREA_ALIASES: dict[str, int] = {
    # 10 — Cần Thơ
    "cần thơ": 10, "can tho": 10, "cantho": 10,
    # 11 — Hồ Chí Minh
    "hồ chí minh": 11, "ho chi minh": 11, "tp.hcm": 11, "tp hcm": 11,
    "hcm": 11, "tphcm": 11, "sài gòn": 11, "sai gon": 11,
    # 12 — Hà Nội
    "hà nội": 12, "ha noi": 12, "hn": 12, "hanoi": 12,
    # 13 — Hải Phòng
    "hải phòng": 13, "hai phong": 13, "haiphong": 13, "hp": 13,
    # 14 — Đà Nẵng
    "đà nẵng": 14, "da nang": 14, "danang": 14, "dn": 14,
    # 15 — Đồng Nai
    "đồng nai": 15, "dong nai": 15, "dongnai": 15,
    # 16 — Bình Dương
    "bình dương": 16, "binh duong": 16, "binhduong": 16,
    # 17 — Long An
    "long an": 17, "longan": 17,
    # 18 — An Giang
    "an giang": 18, "angiang": 18,
    # 19 — Bà Rịa - Vũng Tàu
    "bà rịa - vũng tàu": 19, "ba ria - vung tau": 19, "bà rịa vũng tàu": 19,
    "ba ria vung tau": 19, "vũng tàu": 19, "vung tau": 19, "brvt": 19,
    # 20 — Bắc Giang
    "bắc giang": 20, "bac giang": 20, "bacgiang": 20,
    # 21 — Bắc Kạn
    "bắc kạn": 21, "bac kan": 21, "backan": 21,
    # 22 — Bạc Liêu
    "bạc liêu": 22, "bac lieu": 22, "baclieu": 22,
    # 23 — Bắc Ninh
    "bắc ninh": 23, "bac ninh": 23, "bacninh": 23,
    # 24 — Bến Tre
    "bến tre": 24, "ben tre": 24, "bentre": 24,
    # 25 — Bình Định
    "bình định": 25, "binh dinh": 25, "binhdinh": 25,
    # 26 — Bình Phước
    "bình phước": 26, "binh phuoc": 26, "binhphuoc": 26,
    # 27 — Bình Thuận
    "bình thuận": 27, "binh thuan": 27, "binhthuan": 27,
    # 28 — Cà Mau
    "cà mau": 28, "ca mau": 28, "camau": 28,
    # 29 — Cao Bằng
    "cao bằng": 29, "cao bang": 29, "caobang": 29,
    # 30 — Đắk Lắk
    "đắk lắk": 30, "dak lak": 30, "daklak": 30, "đắc lắc": 30, "dac lac": 30,
    # 31 — Đắk Nông
    "đắk nông": 31, "dak nong": 31, "daknong": 31,
    # 32 — Điện Biên
    "điện biên": 32, "dien bien": 32, "dientbien": 32,
    # 33 — Đồng Tháp
    "đồng tháp": 33, "dong thap": 33, "dongthap": 33,
    # 34 — Gia Lai
    "gia lai": 34, "gialai": 34,
    # 35 — Hà Nam
    "hà nam": 35, "ha nam": 35, "hanam": 35,
    # 36 — Hà Giang
    "hà giang": 36, "ha giang": 36, "hagiang": 36,
    # 37 — Hà Tĩnh
    "hà tĩnh": 37, "ha tinh": 37, "hatinh": 37,
    # 38 — Hải Dương
    "hải dương": 38, "hai duong": 38, "haiduong": 38,
    # 39 — Hậu Giang
    "hậu giang": 39, "hau giang": 39, "haugiang": 39,
    # 40 — Hòa Bình
    "hòa bình": 40, "hoa binh": 40, "hoabinh": 40,
    # 41 — Hưng Yên
    "hưng yên": 41, "hung yen": 41, "hungyen": 41,
    # 42 — Khánh Hòa
    "khánh hòa": 42, "khanh hoa": 42, "khanhhoa": 42, "nha trang": 42,
    # 43 — Kiên Giang
    "kiên giang": 43, "kien giang": 43, "kiengiang": 43, "phú quốc": 43,
    # 44 — Kon Tum
    "kon tum": 44, "kontum": 44,
    # 45 — Lai Châu
    "lai châu": 45, "lai chau": 45, "laichau": 45,
    # 46 — Lâm Đồng
    "lâm đồng": 46, "lam dong": 46, "lamdong": 46, "đà lạt": 46, "da lat": 46,
    # 47 — Lạng Sơn
    "lạng sơn": 47, "lang son": 47, "langson": 47,
    # 48 — Lào Cai
    "lào cai": 48, "lao cai": 48, "laocai": 48, "sa pa": 48, "sapa": 48,
    # 49 — Nam Định
    "nam định": 49, "nam dinh": 49, "namdinh": 49,
    # 50 — Nghệ An
    "nghệ an": 50, "nghe an": 50, "nghean": 50,
    # 51 — Ninh Bình
    "ninh bình": 51, "ninh binh": 51, "ninhbinh": 51,
    # 52 — Ninh Thuận
    "ninh thuận": 52, "ninh thuan": 52, "ninhthuan": 52,
    # 53 — Phú Thọ
    "phú thọ": 53, "phu tho": 53, "phutho": 53,
    # 54 — Phú Yên
    "phú yên": 54, "phu yen": 54, "phuyen": 54,
    # 55 — Quảng Bình
    "quảng bình": 55, "quang binh": 55, "quangbinh": 55,
    # 56 — Quảng Nam
    "quảng nam": 56, "quang nam": 56, "quangnam": 56, "hội an": 56,
    # 57 — Quảng Ninh
    "quảng ninh": 57, "quang ninh": 57, "quangninh": 57, "hạ long": 57, "ha long": 57,
    # 58 — Quảng Trị
    "quảng trị": 58, "quang tri": 58, "quangtri": 58,
    # 59 — Sóc Trăng
    "sóc trăng": 59, "soc trang": 59, "soctrang": 59,
    # 60 — Sơn La
    "sơn la": 60, "son la": 60, "sonla": 60,
    # 61 — Tây Ninh
    "tây ninh": 61, "tay ninh": 61, "tayninh": 61,
    # 62 — Thái Bình
    "thái bình": 62, "thai binh": 62, "thaibinh": 62,
    # 63 — Thái Nguyên
    "thái nguyên": 63, "thai nguyen": 63, "thainguyen": 63,
    # 64 — Thanh Hóa
    "thanh hóa": 64, "thanh hoa": 64, "thanhhoa": 64,
    # 65 — Tiền Giang
    "tiền giang": 65, "tien giang": 65, "tiengiang": 65,
    # 66 — Trà Vinh
    "trà vinh": 66, "tra vinh": 66, "travinh": 66,
    # 67 — Tuyên Quang
    "tuyên quang": 67, "tuyen quang": 67, "tuyenquang": 67,
    # 68 — Vĩnh Long
    "vĩnh long": 68, "vinh long": 68, "vinhlong": 68,
    # 69 — Vĩnh Phúc
    "vĩnh phúc": 69, "vinh phuc": 69, "vinhphuc": 69,
    # 70 — Yên Bái
    "yên bái": 70, "yen bai": 70, "yenbai": 70,
    # 71 — Quảng Ngãi
    "quảng ngãi": 71, "quang ngai": 71, "quangngai": 71,
    # 2109 — Thừa Thiên - Huế
    "thừa thiên - huế": 2109, "thua thien - hue": 2109,
    "thừa thiên huế": 2109, "thua thien hue": 2109, "huế": 2109, "hue": 2109,
}


def _area_alias_code(text: str) -> int | None:
    """Tra mã tỉnh QMe cho một câu trả lời area; None nếu không nhận dạng được.

    Thử nguyên chuỗi trước. Câu area chọn tới cấp quận/huyện được QMe export dạng
    ``"Quận; Tỉnh"`` (VD ``"Cầu Giấy; Hà Nội"``) → khi không khớp, thử phần sau
    dấu ``;`` cuối cùng (tên tỉnh).
    """
    tl = str(text).strip().lower()
    if tl in _AREA_ALIASES:
        return _AREA_ALIASES[tl]
    if ";" in tl:
        province = tl.rsplit(";", 1)[1].strip()
        if province in _AREA_ALIASES:
            return _AREA_ALIASES[province]
    return None

_GENDER_RECODE: dict[str, int] = {
    "nam": 1, "male": 1, "1": 1, "m": 1,
    "nữ": 2, "nu": 2, "female": 2, "2": 2, "f": 2,
}

# "don't know" variants for personal-income → always code 99
_INCOME_DONT_KNOW: frozenset[str] = frozenset({
    "tôi không biết", "toi khong biet", "không biết", "khong biet",
    "don't know", "dont know", "i don't know", "i dont know",
    "prefer not to say", "prefer not to answer",
})


def _recode_gender(value: Any) -> Any:
    """Recode giới tính dạng text: ``'Nam'/'Male'/'m'/'1'`` → 1, ``'Nữ'/'Female'/'f'/'2'`` → 2.

    Parameters
    ----------
    value : Any
        Câu trả lời gốc (so sánh sau khi strip + lowercase).

    Returns
    -------
    Any
        1/2, hoặc ``value`` gốc nếu không khớp ``_GENDER_RECODE``.
    """
    return _GENDER_RECODE.get(str(value).strip().lower(), value)


def _income_lower_bound(text: str) -> float:
    """Lấy cận dưới (số đầu tiên) từ chuỗi khoảng thu nhập VND, dùng làm key sort.

    Được ``encode_records`` dùng để sắp xếp các khoảng personal-income từ thấp đến cao.

    '10,000,001 - 15,000,000 VND' → 10000001.0
    'Under 5,000,000 VND'         → 0.0 (theo mô tả gốc; thực tế code lấy số đầu tiên
                                    tìm được nên sẽ ra 5000000.0 — vẫn sort đúng vị trí
                                    thấp nhất nếu các khoảng không chồng nhau)
    'Over 70,000,000 VND'         → 70000000.0
    Không nhận dạng được          → inf  (xếp cuối)

    Parameters
    ----------
    text : str
        Nhãn khoảng thu nhập.

    Returns
    -------
    float
    """
    import re
    nums = re.findall(r'[\d,]+', text)
    if not nums:
        return float('inf')
    try:
        return float(nums[0].replace(',', ''))
    except ValueError:
        return float('inf')


def _col_to_meta_map(metadata: dict) -> dict[str, dict]:
    """Dựng lookup ``{"q{position}": metadata_entry}`` từ metadata.

    Parameters
    ----------
    metadata : dict
        Kết quả ``parse_metadata``; đọc ``metadata["questions"]``, bỏ qua entry không
        có ``position``.

    Returns
    -------
    dict[str, dict]
    """
    return {
        f"q{meta['position']}": meta
        for meta in metadata["questions"].values()
        if "position" in meta
    }


def encode_records(
    raw_records: list[dict],
    metadata: dict,
    encoding_map: dict[str, dict[str, int]] | None = None,   # kept for compat, ignored
) -> list[dict]:
    """Mã hoá câu trả lời trong record thô thành code số.

    Bước 2 của đường row-pages, được ``IngestionStep._run_rows`` gọi sau ``parse_rows``.

    SA  (singlechoice)      → int            (API đã trả sẵn code số nguyên)
    SA  gender              → int  1/2       (text → code qua _GENDER_RECODE)
    SA  area                → int  10-71/2109  (text → mã tỉnh QMe qua _AREA_ALIASES;
                                               tỉnh không nhận dạng được → code 9000+
                                               theo thứ tự chữ cái, nhãn = text gốc,
                                               kèm warning)
    SA  personal-income     → int  1-12/99   (các khoảng text gặp trong data được sort
                                               theo cận dưới, đánh code 1..N; biến thể
                                               "không biết" → 99)
    MA  (multiplechoice)    → "1;3;5"        (API đã trả sẵn chuỗi code)
    ranking                 → "2;1;3"        (tương tự)
    NUM                     → int / float    (parse chuỗi số)

    Tác dụng phụ: ghi đè ``choices_i18n`` của câu area (= ``AREA_BASE_CHOICES``) và câu
    personal-income (các khoảng đã sort + "99") ngay trong ``metadata`` (in-place) để
    xuất hiện trong metadata.json. Cột meta, cột không có trong metadata và giá trị rỗng
    được giữ nguyên.

    Parameters
    ----------
    raw_records : list[dict]
        Kết quả ``parse_rows``.
    metadata : dict
        Kết quả ``parse_metadata`` (bị sửa in-place như trên).
    encoding_map : dict[str, dict[str, int]] | None, default None
        Giữ để tương thích ngược, bị bỏ qua.

    Returns
    -------
    list[dict]
        Danh sách record đã mã hoá (record mới, không sửa ``raw_records``).
    """
    col_to_meta = _col_to_meta_map(metadata)

    import copy as _copy

    # ── Pre-pass: discover area city values → build per-column code maps ──────
    # Mutates metadata["questions"][...]["choices_i18n"] in-place to record
    # any auto-assigned city codes so they appear in metadata.json.
    area_code_maps: dict[str, dict[str, int]] = {}   # col → {text_lower: code}

    for col, q in col_to_meta.items():
        if q.get("synthetic_type") != "area":
            continue
        # Collect every unique (non-empty) text answer for this column
        seen: set[str] = set()
        for rec in raw_records:
            val = str(rec.get(col, "")).strip()
            if val:
                seen.add(val)

        # Build code map from QMe 63-province alias table.
        # Unknown province names get codes 9000+ (sorted → stable), with the
        # original text as label, so they are never left uncoded.
        code_map: dict[str, int] = {}   # text_lower → int code
        choices: dict[str, dict] = _copy.deepcopy(AREA_BASE_CHOICES)
        next_code = 9000

        for text in sorted(seen):
            tl = text.lower()
            if tl in code_map:
                continue
            alias_code = _area_alias_code(text)
            if alias_code is not None:
                code_map[tl] = alias_code
            else:
                while str(next_code) in choices:
                    next_code += 1
                code_map[tl] = next_code
                choices[str(next_code)] = {"vi": text, "en": text}
                import logging as _log
                _log.getLogger(__name__).warning(
                    "[area recode] unknown province '%s' → code %d", text, next_code
                )
                next_code += 1

        # Persist discovered choices back into metadata (for metadata.json output)
        q["choices_i18n"] = choices
        area_code_maps[col] = code_map

    # ── Pre-pass: discover personal-income values → sorted code map ──────────
    # Codes are assigned in ascending income order (lowest range = 1).
    # "Don't know" variants are always mapped to 99.
    income_code_maps: dict[str, dict[str, int]] = {}   # col → {text_lower: code}

    for col, q in col_to_meta.items():
        if q.get("synthetic_type") != "personal-income":
            continue

        seen_income: set[str] = set()
        for rec in raw_records:
            val = str(rec.get(col, "")).strip()
            if val:
                seen_income.add(val)

        # Separate "don't know" from actual range strings
        dont_know_texts: list[str] = []
        range_texts: list[str] = []
        for text in seen_income:
            if text.strip().lower() in _INCOME_DONT_KNOW:
                dont_know_texts.append(text)
            else:
                range_texts.append(text)

        # Sort ranges by lower bound (smallest income first)
        range_texts.sort(key=_income_lower_bound)

        code_map_inc: dict[str, int] = {}
        choices_inc: dict[str, dict] = {}
        for i, text in enumerate(range_texts, 1):
            code_map_inc[text.strip().lower()] = i
            choices_inc[str(i)] = {"vi": text, "en": text}

        for text in dont_know_texts:
            code_map_inc[text.strip().lower()] = 99
        choices_inc["99"] = {"vi": "Tôi không biết", "en": "Don't know"}

        q["choices_i18n"] = choices_inc
        income_code_maps[col] = code_map_inc

    # ── Main encode pass ──────────────────────────────────────────────────────
    encoded: list[dict] = []

    for record in raw_records:
        new_rec: dict[str, Any] = {}
        for col, value in record.items():
            q = col_to_meta.get(col)
            if q is None or col in _ROW_META or not value:
                new_rec[col] = value
                continue

            atype          = q["answer_type"]
            synthetic_type = q.get("synthetic_type", "")

            if atype == "SA":
                if synthetic_type == "gender":
                    new_rec[col] = _recode_gender(value)
                elif synthetic_type == "area":
                    tl = str(value).strip().lower()
                    cmap = area_code_maps.get(col, {})
                    new_rec[col] = cmap.get(tl, value)
                elif synthetic_type == "personal-income":
                    tl = str(value).strip().lower()
                    cmap = income_code_maps.get(col, {})
                    new_rec[col] = cmap.get(tl, value)
                else:
                    try:
                        new_rec[col] = int(value)
                    except (ValueError, TypeError):
                        new_rec[col] = value
            elif atype == "NUM":
                new_rec[col] = _parse_number(value)
            else:
                new_rec[col] = value

        encoded.append(new_rec)

    return encoded


# ─────────────────────────────────────────────
# Step 3 – records → DataFrame
# ─────────────────────────────────────────────

# answer_types excluded entirely from rawdata.csv
EXCLUDED_ANSWER_TYPES = {"audio", "record", "reward", "instruction", "user-name", "user-phone", "photo"}


def records_to_dataframe(records: list[dict], definition: dict, metadata: dict):
    """Dựng DataFrame có thứ tự: cột meta + q1…qN (+ cột _other và sub-col matrix).

    Bước 3 của đường row-pages, được ``IngestionStep._run_rows`` gọi. Thứ tự cột theo
    thứ tự câu trong ``definition["questions"]``; câu matrix bung theo ``children`` của
    metadata; mỗi cột other_text đứng ngay sau cột cha. Cột other_text được tạo sẵn từ
    ``other_choice_codes`` trong metadata (kể cả khi không có data) và bổ sung các cột
    other thực tế trong record (VD fallback ``_other``). Cột thiếu trong data được thêm
    với giá trị ``""``; NaN → ``""``.

    Cột câu hỏi được đổi tên từ key nội bộ ``q{pos}`` sang field ``label`` của câu
    (sub-col matrix → ``{label}_r{row_index}``, other → ``{label}_o{code}`` /
    ``{label}_other``).

    Parameters
    ----------
    records : list[dict]
        Record đã mã hoá (kết quả ``encode_records``).
    definition : dict
        Response get_survey_definition (dùng thứ tự ``questions`` và ``position``).
    metadata : dict
        Kết quả ``parse_metadata``.

    Returns
    -------
    pd.DataFrame

    Raises
    ------
    ValueError
        Khi có label trùng nhau (tên cột rawdata phải duy nhất).
    """
    import pandas as pd

    col_to_meta = _col_to_meta_map(metadata)

    meta_cols = [
        "task_id", "date_time", "Key_in_date", "lastmodified_date",
        "profile_status",
    ]

    _MATRIX_TYPES = {"Matrix_SA", "Matrix_MA", "Matrix_NUM"}

    # Matches:  q7_o9        (regular other)
    #           q7_other     (regular other fallback)
    #           q29_r1_o9    (matrix sub other)
    #           q29_r1_other (matrix sub other fallback)
    _OTHER_COL_RE = re.compile(
        r"^q(\d+)"              # group 1: pos
        r"(?:_r(\d+))?"         # group 2: row (matrix only, optional)
        r"_(o(\d+)|other)$"     # group 3: full suffix, group 4: code (if _o{N})
    )

    # Collect other-text cols, grouped by their "parent" internal col name
    # {parent_col: [other_col, ...]}
    # e.g. "q7"     → ["q7_o9"]
    #      "q29_r1" → ["q29_r1_o9"]
    other_by_parent: dict[str, list[str]] = {}

    # Seed from metadata other_choice_codes — ensures columns exist even with no data
    col_to_meta_map = _col_to_meta_map(metadata)
    for q in definition.get("questions", []):
        col   = f"q{q['position']}"
        meta  = col_to_meta_map.get(col)
        if meta is None:
            continue
        atype = meta.get("answer_type", "")
        if atype in _MATRIX_TYPES:
            # matrix: other codes live on each sub-question
            for sub_key, sub_meta in meta.get("sub_questions", {}).items():
                for code in sub_meta.get("other_choice_codes", []):
                    other_col = f"{sub_key}_o{code}"
                    bucket = other_by_parent.setdefault(sub_key, [])
                    if other_col not in bucket:
                        bucket.append(other_col)
        else:
            for code in meta.get("other_choice_codes", []):
                other_col = f"{col}_o{code}"
                bucket = other_by_parent.setdefault(col, [])
                if other_col not in bucket:
                    bucket.append(other_col)

    # Supplement with any actual other cols found in records (e.g. _other fallback)
    for rec in records:
        for k in rec:
            m = _OTHER_COL_RE.match(k)
            if m:
                pos_str = m.group(1)
                row_str = m.group(2)
                parent  = f"q{pos_str}_r{row_str}" if row_str else f"q{pos_str}"
                bucket  = other_by_parent.setdefault(parent, [])
                if k not in bucket:
                    bucket.append(k)

    def _append_other_cols(parent_col: str, parent_label: str) -> None:
        """Thêm các cột other_text thuộc ``parent_col`` vào q_cols kèm tên mới theo ``parent_label``."""
        for other_col in sorted(other_by_parent.get(parent_col, [])):
            q_cols.append(other_col)
            m = _OTHER_COL_RE.match(other_col)
            code = m.group(4) if m else None
            rename[other_col] = f"{parent_label}_o{code}" if code else f"{parent_label}_other"

    q_cols: list[str] = []          # internal names  (q{pos} / q{pos}_r{row})
    rename: dict[str, str] = {}     # internal → label

    for q in definition.get("questions", []):
        col = f"q{q['position']}"
        meta = col_to_meta.get(col)
        if meta is None:
            continue
        atype  = meta.get("answer_type", "")
        plabel = meta.get("label") or col   # parent label, fallback to q{pos}

        if atype in _MATRIX_TYPES:
            sub_qs = meta.get("sub_questions", {})
            for sub_key in meta.get("children", []):
                q_cols.append(sub_key)
                row_idx   = sub_qs.get(sub_key, {}).get("row_index", sub_key)
                sub_label = f"{plabel}_r{row_idx}"
                rename[sub_key] = sub_label
                _append_other_cols(sub_key, sub_label)
        else:
            q_cols.append(col)
            rename[col] = plabel
            _append_other_cols(col, plabel)

    # ── duplicate label check ─────────────────────────────────────────────────
    label_counts: dict[str, int] = {}
    for lbl in rename.values():
        label_counts[lbl] = label_counts.get(lbl, 0) + 1
    duplicates = sorted(lbl for lbl, cnt in label_counts.items() if cnt > 1)
    if duplicates:
        raise ValueError(
            f"Duplicate question labels detected — rawdata column names must be unique. "
            f"Duplicates: {duplicates}"
        )

    # ── build DataFrame ───────────────────────────────────────────────────────
    all_internal = meta_cols + q_cols

    df = pd.DataFrame(records)
    missing = [col for col in all_internal if col not in df.columns]
    if missing:
        df = pd.concat([df, pd.DataFrame("", index=df.index, columns=missing)], axis=1)
    df = df[all_internal].fillna("")

    # Rename question columns to labels
    df = df.rename(columns=rename)
    all_cols = meta_cols + [rename.get(c, c) for c in q_cols]
    return df[all_cols]
