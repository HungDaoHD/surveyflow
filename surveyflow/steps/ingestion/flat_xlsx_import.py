"""Chuyển 1 workbook Excel phẳng 2 sheet "Question" + "Data" thành cặp MCP chuẩn
(``definition.json`` + ``data_export.csv``), để phần còn lại của pipeline ingestion
(``metadata_parser.parse_metadata`` + ``export_parser.parse_export_csv``/
``convert_export_to_rawdata``) chạy hoàn toàn không đổi.

Cũng nhận file ``.zip`` export của QMe (1 CSV "Question" + 1 CSV data, cùng layout với
2 sheet trên). Được CLI gọi qua tuỳ chọn ``--xlsx-input`` (``surveyflow/cli.py``).

Vì sao có module này
--------------------
Một số survey đến dưới dạng 1 file ``.xlsx`` duy nhất gồm 2 sheet, thay vì JSON chuẩn
của ``get_survey_definition`` + ``data_export.csv`` định dạng "code" của QMe:

- Sheet **"Question"**: mỗi dòng là 1 câu hỏi HOẶC 1 sub-item (lựa chọn / row matrix /
  item trong pool xếp hạng / lựa chọn MA). Các cột: ``Name of items``,
  ``Question type`` (``SA``/``MA``/``FT``/``RANKING``), ``Question(Matrix)`` (nội dung
  câu hỏi dùng chung khi dòng là 1 trong nhiều sub-item), ``Question(Normal)`` (nội dung
  câu hỏi, hoặc nhãn row/lựa chọn khi ``Question(Matrix)`` có giá trị), sau đó là text
  các lựa chọn trong các cột đánh số.
- Sheet **"Data"**: KHỚP với layout export "code" chuẩn của QMe (ô đầu của dòng header
  là ``"Approve"``) — chỉ là được nhúng thành sheet thay vì CSV riêng.

Heuristic gom nhóm (cách sheet "Question" được chuyển thành câu hỏi trong definition)
-------------------------------------------------------------------------------------
Với mỗi cột trong header **thật** của sheet Data (nguồn sự thật về những cột thực sự
tồn tại — một số nhóm sub-item ở sheet Question bị gộp thành ít cột thật hơn, xem dưới):

1. Bỏ hậu tố ``_{digits}`` hoặc ``_o{digits}`` ở cuối để lấy label "base" và gom các
   cột có chung base.
2. Nhóm 1 cột, tìm thấy đúng tên trong sheet Question → câu SA/FT độc lập.
3. Nhóm 1 cột, KHÔNG tìm thấy đúng tên, nhưng sheet Question liệt kê NHIỀU dòng có tên
   bắt đầu bằng ``"{base}_"`` → export thật đã gộp nhóm nhiều item thành 1 cột, nhưng
   bản vá sub-label multiplenumber của chính QMe
   (``export_parser._patch_multiplenumber_headers``) sẽ bung lại thành các cột
   ``{base}_n{k}`` theo từng category lúc parse — mô hình hoá thành ``multiplenumber``.
4. Nhóm 2+ cột, tất cả type ``RANKING`` trong sheet Question → câu ranking; mọi dòng
   trong nhóm lặp lại CÙNG 1 pool item đầy đủ (đã kiểm chứng trên vài survey mẫu), nên
   lựa chọn chỉ đọc từ dòng đầu tiên.
5. Nhóm 2+ cột, tất cả type ``MA`` → câu nhiều lựa chọn; ``Question(Normal)`` là nội dung
   câu hỏi DÙNG CHUNG (lặp lại ở mỗi dòng) và nhãn lựa chọn thật là giá trị cột lựa chọn
   đầu tiên của dòng đó.
6. Nhóm 2+ cột, tất cả type ``SA``, chung text ``Question(Matrix)`` → câu ``Matrix_SA``:
   row đánh key theo hậu tố số, nhãn row = ``Question(Normal)``, columns = danh sách lựa
   chọn (đã kiểm chứng giống hệt nhau giữa các row của nhóm).
7. Cột có hậu tố ``_o{n}`` đánh dấu ô text "khác - ghi rõ" gắn với code lựa chọn ``n``
   trong choices phẳng của nhóm — gắn cờ ``is_other: true`` trong ``choices_i18n``.

Giới hạn đã biết (được báo qua danh sách ``warnings`` trả về — luôn xem lại):

- Chỉ xử lý 4 answer type đã thực sự gặp (``SA``, ``MA``, ``FT``, ``RANKING``). Mọi giá
  trị khác trong cột "Question type" bị skip kèm warning thay vì đoán.
- Sheet nguồn không có bản dịch vi/en — question_i18n / choices_i18n nhân đôi cùng 1
  text vào cả "vi" lẫn "en".
- Field chỉ dành cho phỏng vấn viên (nội dung câu khớp ``[interviewer`` /
  ``do not ask``) và field upload ảnh (label kết thúc bằng ``_PHOTO``) bị loại hẳn khỏi
  ``definition["questions"]`` (không bao giờ hỏi respondent / không có ý nghĩa trong
  data table) — đây là heuristic theo mẫu đặt tên, không phải đảm bảo; kiểm tra
  warnings nếu field ảnh/phỏng vấn viên của survey dùng quy ước đặt tên khác.
"""
from __future__ import annotations

import csv
import json
import re
from pathlib import Path

_SUFFIX_OTHER = re.compile(r"^(.+)_o(\d+)$")
_SUFFIX_IDX   = re.compile(r"^(.+)_(\d+)$")

_HANDLED_QTYPES = {"SA", "MA", "FT", "RANKING"}

# Standard QMe "code"-format report columns - appear on every export
# regardless of survey content, never treated as questions.
QME_SYSTEM_COLS: set[str] = {
    "Approve", "Reject", "Re-do request", "Reason to reject", "Memo", "Edited",
    "Edited by", "Edited ratio", "No.", "Date", "ID", "Country", "Channel", "Method",
    "Login ID", "User name", "IP address (Public user)", "Store ID", "Store Code",
    "Store name", "District", "Ward", "Store address", "Group 1", "Group 2", "Group 3",
    "Area group", "Region 2", "Manager", "Telephone number", "Contact person", "Email",
    "Others 1", "Others 2", "Others 3", "Others 4", "Check in", "Store Latitude",
    "Store Longitude", "User Latitude", "User Longitude", "Check out", "Distance",
    "Task duration", "Speeder Flag", "Speed Ratio", "Speed Percentile (%)",
    "Total Duration (s)", "Num Questions Seen", "Estimated sec", "QC Score Total",
    "SL Points", "OE Points", "Speeder Points", "Median Points", "Comments",
}

_INTERVIEWER_ONLY_RE = re.compile(r"\[interviewer|do not ask", re.IGNORECASE)


def _is_photo_label(label: str) -> bool:
    """Trả True nếu *label* (str) là field ảnh: kết thúc bằng ``_PHOTO`` hoặc bằng ``PHOTO`` (không phân biệt hoa/thường)."""
    return label.upper().endswith("_PHOTO") or label.upper() == "PHOTO"


def _base_and_kind(col: str) -> tuple[str, "int | None", str]:
    """Tách tên cột thành (base, số hậu tố, loại).

    ``"Q5_o9"`` → ``("Q5", 9, "other")``; ``"Q5_3"`` → ``("Q5", 3, "idx")``;
    ``"Q5"`` → ``("Q5", None, "plain")``.

    Parameters
    ----------
    col : str
        Tên cột trong header thật của sheet Data.

    Returns
    -------
    tuple[str, int | None, str]
    """
    m = _SUFFIX_OTHER.match(col)
    if m:
        return m.group(1), int(m.group(2)), "other"
    m = _SUFFIX_IDX.match(col)
    if m:
        return m.group(1), int(m.group(2)), "idx"
    return col, None, "plain"


def read_question_sheet(ws) -> dict[str, dict]:
    """Đọc worksheet openpyxl (sheet "Question") → ``{name: item dict}``.

    Wrapper của ``read_question_rows``; được ``convert_xlsx_to_mcp`` gọi với file .xlsx.

    Parameters
    ----------
    ws : openpyxl.worksheet.worksheet.Worksheet
        Sheet "Question".

    Returns
    -------
    dict[str, dict]
        Xem ``read_question_rows``.
    """
    return read_question_rows(list(ws.iter_rows(values_only=True)))


def read_question_rows(rows: list) -> dict[str, dict]:
    """Các dòng của bảng "Question" (dòng header đầu tiên) → ``{name: item dict}``.

    Bỏ dòng header và các dòng có ô đầu rỗng. Mỗi item gồm: ``name`` (cột 1),
    ``qtype`` (cột 2), ``matrix_text`` (cột 3 — Question(Matrix)), ``normal_text``
    (cột 4 — Question(Normal)), ``choices`` (các ô khác rỗng từ cột 5 trở đi). Tên trùng →
    dòng sau ghi đè dòng trước.

    Parameters
    ----------
    rows : list
        List các tuple/list giá trị dòng (từ openpyxl ``values_only=True`` hoặc
        ``csv.reader``).

    Returns
    -------
    dict[str, dict]
    """
    items: dict[str, dict] = {}
    for r in rows[1:]:
        if not r or not r[0]:
            continue
        name = str(r[0]).strip()
        items[name] = {
            "name": name,
            "qtype": (str(r[1]).strip() if len(r) > 1 and r[1] else ""),
            "matrix_text": (str(r[2]).strip() if len(r) > 2 and r[2] else ""),
            "normal_text": (str(r[3]).strip() if len(r) > 3 and r[3] else ""),
            "choices": [str(c).strip() for c in r[4:] if c not in (None, "")],
        }
    return items


def dump_data_sheet_to_csv(ws, out_path: Path) -> None:
    """Ghi sheet "Data" ra CSV, làm sạch các ký tự xuống dòng trong ô (ô Alt+Enter).

    Nếu không làm sạch, xuống dòng trong ô sẽ phá cơ chế dò header/dòng data theo từng
    dòng của ``export_parser.parse_export_csv`` (hàm đó tách theo newline vật lý, không
    theo ranh giới dòng CSV thật). Wrapper của ``dump_rows_to_csv``.

    Parameters
    ----------
    ws : openpyxl.worksheet.worksheet.Worksheet
        Sheet "Data".
    out_path : Path
        Đường dẫn file CSV đích (thường ``mcp_dir/data_export.csv``).

    Returns
    -------
    None
    """
    dump_rows_to_csv(ws.iter_rows(values_only=True), out_path)


def dump_rows_to_csv(rows, out_path: Path) -> None:
    """Ghi các dòng data ra CSV, thay mọi ký tự xuống dòng trong ô bằng khoảng trắng.

    File ghi với encoding ``utf-8-sig`` (có BOM cho Excel). Được
    ``dump_data_sheet_to_csv`` (xlsx) và ``convert_xlsx_to_mcp`` (zip) gọi.

    Parameters
    ----------
    rows : Iterable
        Iterable các dòng (tuple/list giá trị); ``None`` → ``""``.
    out_path : Path
        Đường dẫn file CSV đích (bị ghi đè).

    Returns
    -------
    None
    """

    def _clean(v: object) -> str:
        """Chuyển giá trị ô *v* thành chuỗi, None → ``""``, xuống dòng → khoảng trắng."""
        if v is None:
            return ""
        return str(v).replace("\r\n", " ").replace("\n", " ").replace("\r", " ")

    with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        for row in rows:
            w.writerow([_clean(v) for v in row])


def _find_real_header(csv_path: Path) -> list[str]:
    """Trả về danh sách cột (đã strip) từ dòng có field đầu tiên là ``'Approve'``.

    Parameters
    ----------
    csv_path : Path
        File data_export.csv vừa ghi (encoding ``utf-8-sig``).

    Returns
    -------
    list[str]

    Raises
    ------
    RuntimeError
        Khi không tìm thấy dòng header (field đầu == ``'Approve'``).
    """
    with open(csv_path, encoding="utf-8-sig") as f:
        for line in f:
            row = next(csv.reader([line]), [])
            if row and row[0].strip() == "Approve":
                return [c.strip() for c in row]
    raise RuntimeError(f"{csv_path}: header row (first field == 'Approve') not found")


def build_definition_from_flat_questions(
    q_items: dict[str, dict],
    real_header: list[str],
    survey_id: int = 1,
    survey_title: str = "",
) -> tuple[dict, list[str]]:
    """Bộ chuyển đổi heuristic lõi — xem docstring của module cho các quy tắc gom nhóm.

    Được ``convert_xlsx_to_mcp`` gọi. Bỏ qua cột rỗng và cột hệ thống
    (``QME_SYSTEM_COLS``), gom cột theo base rồi sinh câu hỏi theo thứ tự xuất hiện trong
    header. ``question_id`` được đánh tuần tự từ 100001, ``position`` từ 1. Mã ``type``/
    ``input_type`` sinh ra (theo quy ước QMe): FT = (1, 0), multiplenumber = (1, 100),
    SA = (2, 0), MA = (3, 0), Matrix_SA = (4, 0), ranking = (6, 0).

    Parameters
    ----------
    q_items : dict[str, dict]
        Kết quả ``read_question_rows`` / ``read_question_sheet``.
    real_header : list[str]
        Header thật của sheet Data (từ ``_find_real_header``).
    survey_id : int, default 1
        Ghi vào ``definition["survey"]["survey_id"]``.
    survey_title : str, default ""
        Ghi vào ``title`` và ``english_title`` của ``definition["survey"]``.

    Returns
    -------
    tuple[dict, list[str]]
        ``(definition_dict, warnings)`` — definition_dict có cùng cấu trúc với response
        của ``get_survey_definition`` (``{"survey": {...}, "questions": [...]}``), dùng
        trực tiếp được cho ``metadata_parser.parse_metadata``; warnings liệt kê mọi cột
        bị skip/loại/giả định (tiền tố ``[skip]``, ``[exclude photo]``,
        ``[exclude interviewer-only]``, ``[assume multiplenumber]``, ``[warn]``).
    """
    groups: dict[str, list[tuple[str, "int|None", str]]] = {}
    order: list[str] = []
    for col in real_header:
        if not col or col in QME_SYSTEM_COLS:
            continue
        base, idx, kind = _base_and_kind(col)
        groups.setdefault(base, []).append((col, idx, kind))
        if base not in order:
            order.append(base)

    questions: list[dict] = []
    warnings: list[str] = []
    qid = 100000
    pos = 0

    for base in order:
        cols = groups[base]
        other_cols = [(c, idx) for c, idx, kind in cols if kind == "other"]
        main_cols  = [(c, idx, kind) for c, idx, kind in cols if kind != "other"]
        if not main_cols:
            warnings.append(f"[skip] {base}: only 'other' column(s), no main sibling")
            continue

        # ── Single column (no siblings under this base) ──────────────────
        # Applies regardless of whether the column name happens to end in a
        # numeric suffix (e.g. "Q53_3") - a trailing digit alone doesn't
        # mean matrix/MA grouping if there's no sibling column to group with.
        if len(main_cols) == 1:
            col = main_cols[0][0]
            item = q_items.get(col)

            if item is not None and _is_photo_label(col):
                warnings.append(f"[exclude photo] {col}")
                continue
            if item is not None and _INTERVIEWER_ONLY_RE.search(item["normal_text"]):
                warnings.append(f"[exclude interviewer-only] {col}")
                continue

            if item is None:
                # Collapsed group (real export shows ONE column, but the
                # Question sheet lists several "{col}_{n}" sub-items) —
                # export_parser's own multiplenumber sub-label patch will
                # re-expand it into per-category "{col}_n{k}" columns at
                # parse time. Modeled as multiplenumber.
                cand_items = [(k, v) for k, v in q_items.items()
                              if k == col or k.startswith(col + "_")]
                if not cand_items:
                    warnings.append(f"[skip] {col}: no match in Question sheet")
                    continue

                def _suffix_num(k: str) -> int:
                    """Lấy số hậu tố ``_{digits}`` cuối của tên *k*; không có → 0."""
                    m = re.search(r"_(\d+)$", k)
                    return int(m.group(1)) if m else 0

                cand_items.sort(key=lambda kv: _suffix_num(kv[0]))
                text = cand_items[0][1]["matrix_text"] or cand_items[0][1]["normal_text"]
                choices_i18n = {
                    str(_suffix_num(k) or (i + 1)): {"vi": v["normal_text"], "en": v["normal_text"]}
                    for i, (k, v) in enumerate(cand_items)
                }
                warnings.append(
                    f"[assume multiplenumber] {col}: collapsed to 1 real column but "
                    f"Question sheet lists {len(cand_items)} sub-items - verify once "
                    "real data confirms export_parser expands it"
                )
                pos += 1
                qid += 1
                questions.append({
                    "position": pos, "question_id": qid, "label": col,
                    "type": 1, "input_type": 100,
                    "question_i18n": {"vi": text, "en": text},
                    "mandatory": False, "status": 1, "choices_i18n": choices_i18n,
                })
                continue

            qtype = item["qtype"]
            text  = item["normal_text"]
            if qtype not in _HANDLED_QTYPES:
                warnings.append(f"[skip] {col}: unhandled qtype={qtype!r}")
                continue

            pos += 1
            qid += 1
            if qtype == "FT":
                q = {
                    "position": pos, "question_id": qid, "label": col,
                    "type": 1, "input_type": 0,
                    "question_i18n": {"vi": text, "en": text},
                    "mandatory": False, "status": 1, "choices_i18n": {},
                }
            elif qtype == "SA":
                choices_i18n = {
                    str(i + 1): {"vi": c, "en": c}
                    for i, c in enumerate(item["choices"])
                }
                q = {
                    "position": pos, "question_id": qid, "label": col,
                    "type": 2, "input_type": 0,
                    "question_i18n": {"vi": text, "en": text},
                    "mandatory": False, "status": 1, "choices_i18n": choices_i18n,
                }
            else:
                warnings.append(f"[skip] {col}: standalone qtype={qtype} unexpected "
                                 "for a single column (MA/RANKING normally need siblings)")
                pos -= 1
                qid -= 1
                continue

            _apply_other(q, other_cols, warnings)
            questions.append(q)
            continue

        # ── Grouped columns (MA / Matrix_SA / ranking) ──────────────────
        items_found = [(c, idx, q_items.get(c)) for c, idx, kind in main_cols]
        missing = [c for c, idx, it in items_found if it is None]
        if missing:
            warnings.append(f"[skip] {base}: grouped columns missing from "
                             f"Question sheet: {missing}")
            continue

        qtypes = {it["qtype"] for _, _, it in items_found}
        pos += 1
        qid += 1

        if qtypes == {"RANKING"}:
            first_item = items_found[0][2]
            text = first_item["normal_text"]
            choices_i18n = {
                str(i + 1): {"vi": c, "en": c}
                for i, c in enumerate(first_item["choices"])
            }
            questions.append({
                "position": pos, "question_id": qid, "label": base,
                "type": 6, "input_type": 0,
                "question_i18n": {"vi": text, "en": text},
                "mandatory": False, "status": 1, "choices_i18n": choices_i18n,
            })
            continue

        if qtypes == {"MA"}:
            # normal_text (col3) is the SHARED question text, repeated on
            # every sub-item row; the actual choice label is choices[0].
            text = items_found[0][2]["normal_text"]
            items_sorted = sorted(items_found, key=lambda t: t[1])
            choices_i18n = {
                str(idx): {
                    "vi": (it["choices"][0] if it["choices"] else it["normal_text"]),
                    "en": (it["choices"][0] if it["choices"] else it["normal_text"]),
                }
                for _, idx, it in items_sorted
            }
            q = {
                "position": pos, "question_id": qid, "label": base,
                "type": 3, "input_type": 0,
                "question_i18n": {"vi": text, "en": text},
                "mandatory": False, "status": 1, "choices_i18n": choices_i18n,
            }
            _apply_other(q, other_cols, warnings)
            questions.append(q)
            continue

        if qtypes == {"SA"}:
            # Matrix_SA: matrix_text shared question, normal_text = row
            # label, choices shared across all rows.
            first_item = items_found[0][2]
            matrix_text = first_item["matrix_text"] or first_item["normal_text"]
            rows_map = {str(idx): it["normal_text"] for _, idx, it in items_found}
            columns_i18n = {
                str(i + 1): {"vi": c, "en": c}
                for i, c in enumerate(first_item["choices"])
            }
            questions.append({
                "position": pos, "question_id": qid, "label": base,
                "type": 4, "input_type": 0,
                "question_i18n": {"vi": matrix_text, "en": matrix_text},
                "mandatory": False, "status": 1,
                "choices_i18n": {"rows": rows_map, "columns": columns_i18n},
            })
            continue

        pos -= 1
        qid -= 1
        warnings.append(f"[skip] {base}: mixed/unhandled qtypes={qtypes}")

    definition = {
        "survey": {
            "survey_id": survey_id,
            "title": survey_title,
            "english_title": survey_title,
            "status": "active",
            "start_date": "",
            "end_date": "",
        },
        "questions": questions,
    }
    return definition, warnings


def _apply_other(q: dict, other_cols: list[tuple[str, int]], warnings: list[str]) -> None:
    """Gắn cờ ``is_other: true`` cho các lựa chọn có cột ``_o{code}`` tương ứng.

    Được ``build_definition_from_flat_questions`` gọi cho câu SA đơn và câu MA.

    Parameters
    ----------
    q : dict
        Câu hỏi definition đang dựng; ``q["choices_i18n"]`` bị sửa in-place.
    other_cols : list[tuple[str, int]]
        Các cặp (tên cột other, code lựa chọn) của nhóm.
    warnings : list[str]
        Danh sách warning, được append khi code không có trong ``choices_i18n``.

    Returns
    -------
    None
    """
    ci =q.get("choices_i18n", {})
    for other_col, code in other_cols:
        key = str(code)
        if key in ci:
            ci[key]["is_other"] = True
        else:
            warnings.append(
                f"[warn] {other_col}: is_other code {code} not found in "
                f"{q.get('label')}'s choices_i18n"
            )


def _read_qme_zip(zip_path: Path) -> "tuple[list, list]":
    """Đọc file .zip export của QMe → (các dòng Question, các dòng data).

    Zip phải chứa đúng 1 CSV có tên chứa "Question" (bảng Question, không phân biệt
    hoa/thường) và đúng 1 CSV data (cùng layout với sheet "Data"). Đọc với encoding
    ``utf-8-sig``. Được ``convert_xlsx_to_mcp`` gọi khi input có đuôi ``.zip``.

    Parameters
    ----------
    zip_path : Path
        Đường dẫn file .zip.

    Returns
    -------
    tuple[list, list]
        ``(q_rows, data_rows)`` — list các dòng (list chuỗi) từ ``csv.reader``.

    Raises
    ------
    ValueError
        Khi zip không có đúng 1 CSV Question và 1 CSV data.
    zipfile.BadZipFile
        Khi file không phải zip hợp lệ.
    """
    import io
    import zipfile

    q_rows: list = []
    data_rows: list = []
    with zipfile.ZipFile(zip_path) as z:
        csvs = [n for n in z.namelist() if n.lower().endswith(".csv") and not n.endswith("/")]
        q_names = [n for n in csvs if "question" in n.rsplit("/", 1)[-1].lower()]
        d_names = [n for n in csvs if n not in q_names]
        if len(q_names) != 1 or len(d_names) != 1:
            raise ValueError(
                f"{zip_path}: expected one Question CSV and one data CSV, found {csvs}")
        for name, target in ((q_names[0], q_rows), (d_names[0], data_rows)):
            with z.open(name) as fh:
                text = io.TextIOWrapper(fh, encoding="utf-8-sig", newline="")
                target.extend(csv.reader(text))
    return q_rows, data_rows


def convert_xlsx_to_mcp(
    xlsx_path: "str | Path",
    mcp_dir: "str | Path",
    survey_title: str = "",
    survey_id: int = 1,
) -> dict:
    """Đọc *xlsx_path* (workbook 2 sheet "Question"+"Data", hoặc .zip QMe) và ghi
    ``definition.json`` + ``data_export.csv`` vào *mcp_dir*.

    Kết quả sẵn sàng cho luồng ingestion chuẩn ``surveyflow-run --mcp-dir ...
    --export-csv ...`` (hoặc lối tắt ``--xlsx-input``, vốn gọi thẳng hàm này). Tạo
    *mcp_dir* nếu chưa có; ghi đè 2 file đích.

    Parameters
    ----------
    xlsx_path : str | Path
        File .xlsx (phải có đủ 2 sheet "Question" và "Data") hoặc file .zip export QMe.
    mcp_dir : str | Path
        Thư mục đích (VD ``output/SURVEY_NAME/mcp``).
    survey_title : str, default ""
        Tiêu đề survey ghi vào definition; rỗng → dùng tên file (``xlsx_path.stem``).
    survey_id : int, default 1
        survey_id ghi vào definition.

    Returns
    -------
    dict
        ``{"definition_path": str, "data_export_path": str, "warnings": [...]}``.
        Luôn xem lại ``warnings`` — chúng đánh dấu mọi cột bị skip/giả định.

    Raises
    ------
    ValueError
        Khi file .xlsx thiếu sheet "Question" hoặc "Data", hoặc zip không đúng cấu trúc.
    RuntimeError
        Khi data_export.csv không có dòng header bắt đầu bằng ``'Approve'``.
    """
    xlsx_path = Path(xlsx_path)
    mcp_dir   = Path(mcp_dir)
    mcp_dir.mkdir(parents=True, exist_ok=True)
    data_export_path = mcp_dir / "data_export.csv"

    if xlsx_path.suffix.lower() == ".zip":
        q_rows, data_rows = _read_qme_zip(xlsx_path)
        q_items = read_question_rows(q_rows)
        dump_rows_to_csv(data_rows, data_export_path)
    else:
        import openpyxl
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        missing_sheets = {"Question", "Data"} - set(wb.sheetnames)
        if missing_sheets:
            raise ValueError(
                f"{xlsx_path}: expected sheets 'Question' and 'Data', "
                f"missing {sorted(missing_sheets)} (found {wb.sheetnames})"
            )
        q_items = read_question_sheet(wb["Question"])
        dump_data_sheet_to_csv(wb["Data"], data_export_path)

    real_header = _find_real_header(data_export_path)
    definition, warnings = build_definition_from_flat_questions(
        q_items, real_header,
        survey_id=survey_id,
        survey_title=survey_title or xlsx_path.stem,
    )

    definition_path = mcp_dir / "definition.json"
    definition_path.write_text(
        json.dumps(definition, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    return {
        "definition_path":  str(definition_path),
        "data_export_path": str(data_export_path),
        "warnings":          warnings,
    }
