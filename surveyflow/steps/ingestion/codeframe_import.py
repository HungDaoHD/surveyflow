"""Import file codeframe của coder vào các file của Workflow C.

Vai trò: thay cho việc Claude tự classify câu FT khi đã có codeframe do coder
làm tay. Chạy bằng CLI ``surveyflow-codeframe <file.xlsx> --data-dir
output/SURVEY/data`` (hàm ``main``) hoặc gọi ``import_codeframe`` từ Python.

Input — file codeframe .xlsx coder điền tay (cùng layout mà dpkits đọc):

* Sheet ``<Q>-CODE``: dòng 2 = header gồm ``RESPONDENTID``, ``COLUMN NAME``,
  ``VERBATIM``, ``CODING`` (các code cách nhau bằng ``\\``; thực tế code
  cũng tách theo ``/ ; , |``); mỗi verbatim 1 dòng, nhiều dòng (VD ``Q5_Y1``,
  ``Q5_Y2``) của cùng 1 respondent được gộp lại.
* Sheet ``<Q>`` (codelist): ô B1 = nội dung câu hỏi; dòng 3 = header gồm
  ``CODE``, ``LABEL VNI`` (tuỳ chọn ``LABEL ENG``, ``RECODE``, ``NOTES``);
  dòng có ``RECODE`` bị bỏ qua; dòng không có ``CODE`` mở 1 net, net đó gồm
  các code ở các dòng bên dưới cho tới net kế tiếp.
* Sheet ``RAWDATA`` / ``DATABASE`` / ``VERBATIM`` bị bỏ qua.

Output (trong ``data_dir``):

* ``ft_codelist_<Q>.json`` — ``{"question", "label", "codes": [{code, label}],
  "nets": [{label, codes}]}``. Ví dụ::

      {"question": "Q5", "label": "Lý do chọn",
       "codes": [{"code": 1, "label": "Giá rẻ"}, {"code": 99, "label": "No answer"}],
       "nets": [{"label": "Giá cả", "codes": [1]}]}

* ``ft_coded.csv`` — ``resp_id`` + các cột 0/1 ``<Q>_c<code>``, gộp vào file
  có sẵn (cột của các câu được import bị thay, cột câu khác giữ nguyên).
  Respondent không có trong sheet của 1 câu thì để trống ở câu đó.

Sau đó pipeline tự thêm mỗi câu đã code thành câu MA ``<Q>_OE``
(``derive.load_ft_coded``).
"""
from __future__ import annotations

import argparse
import json
import logging
import re
from pathlib import Path

import pandas as pd

logger = logging.getLogger(__name__)

SKIP_SHEETS = {"RAWDATA", "DATABASE", "VERBATIM"}
NO_ANSWER = 99


def _norm_id(v) -> str:
    """Chuẩn hoá respondent ID ``v`` thành chuỗi: bỏ khoảng trắng và đuôi ``.0`` của số đọc từ Excel (VD 123.0 → "123")."""
    s = str(v).strip()
    return s[:-2] if re.fullmatch(r"-?\d+\.0", s) else s


def _code(v) -> "int | None":
    """Đọc 1 code nguyên từ ô ``v``.

    Parameters
    ----------
    v : Any
        Giá trị ô (số, chuỗi, None/NaN).

    Returns
    -------
    int | None
        Code nguyên; ``None`` nếu trống, không phải số, hoặc không nguyên.
    """
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v).strip()
    if not s:
        return None
    try:
        f = float(s)
    except ValueError:
        return None
    return int(f) if f.is_integer() else None


def _header_frame(raw: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """Lấy dòng ``header_row`` của sheet thô làm header, trả phần dữ liệu bên dưới.

    Tên cột được chuẩn hoá: viết hoa, ``_`` → khoảng trắng; ô header trống →
    ``_<i>``.

    Parameters
    ----------
    raw : pd.DataFrame
        Sheet đọc với ``header=None``.
    header_row : int
        Chỉ số dòng header (0-based): 1 cho sheet ``-CODE``, 2 cho codelist.

    Returns
    -------
    pd.DataFrame
        Dữ liệu dưới header, index đánh lại từ 0.
    """
    cols =[str(c).strip().upper().replace("_", " ") if pd.notna(c) else f"_{i}"
            for i, c in enumerate(raw.iloc[header_row].tolist())]
    out = raw.iloc[header_row + 1:].copy()
    out.columns = cols
    return out.reset_index(drop=True)


def read_codeframe(xlsx_path: "str | Path") -> "dict[str, dict]":
    """Đọc file codeframe thành dict theo từng câu hỏi.

    Kết quả: ``{Q: {"label", "codes": {code: label}, "nets": [...], "coding": {resp_id: set(codes)}}}``.
    Sheet codelist được nhận diện khi có ≥ 3 dòng, ≥ 2 cột và có cột
    ``CODE`` ở dòng 3; nhãn lấy từ ``LABEL VNI`` → ``LABEL`` → ``LABEL ENG``;
    nhãn trống → "Code N"; net không có code nào bị bỏ. Một respondent có
    dòng nhưng CODING trống vẫn có mặt với tập code rỗng. Gọi bởi
    ``import_codeframe``.

    Parameters
    ----------
    xlsx_path : str | Path
        Đường dẫn file codeframe .xlsx.

    Returns
    -------
    dict[str, dict]
        Thông tin codelist + coding theo label câu hỏi (tên sheet).

    Raises
    ------
    ValueError
        Khi sheet codelist không có cột nhãn, sheet ``<Q>-CODE`` không có
        sheet codelist ``<Q>`` tương ứng, hoặc thiếu cột ``RESPONDENTID`` /
        ``CODING``.
    """
    sheets = pd.read_excel(xlsx_path, sheet_name=None, header=None, dtype=object)
    out: dict[str, dict] = {}
    for name, raw in sheets.items():
        up = name.strip().upper()
        if up in SKIP_SHEETS or up.endswith("-CODE"):
            continue
        if raw.shape[0] < 3 or raw.shape[1] < 2:
            continue
        f = _header_frame(raw, 2)
        if "CODE" not in f.columns:
            continue
        lbl_col = next((c for c in ("LABEL VNI", "LABEL", "LABEL ENG") if c in f.columns), None)
        if lbl_col is None:
            raise ValueError(f"{xlsx_path} sheet '{name}': no 'LABEL VNI' column")
        if "RECODE" in f.columns:
            f = f[f["RECODE"].isna()]
        codes: dict[int, str] = {}
        nets: list[dict] = []
        for _, r in f.iterrows():
            c = _code(r["CODE"])
            lab = "" if pd.isna(r[lbl_col]) else str(r[lbl_col]).strip()
            if c is None:
                if lab:
                    nets.append({"label": lab, "codes": []})
                continue
            codes[c] = lab or f"Code {c}"
            if nets:
                nets[-1]["codes"].append(c)
        q_label = raw.iat[0, 1]
        out[name.strip()] = {"label": "" if pd.isna(q_label) else str(q_label).strip(),
                             "codes": codes, "nets": [n for n in nets if n["codes"]],
                             "coding": {}}

    for name, raw in sheets.items():
        if not name.strip().upper().endswith("-CODE"):
            continue
        q = name.strip()[:-5]
        if q not in out:
            raise ValueError(f"{xlsx_path}: sheet '{name}' has no codelist sheet '{q}'")
        f = _header_frame(raw, 1)
        if "RESPONDENTID" not in f.columns or "CODING" not in f.columns:
            raise ValueError(f"{xlsx_path} sheet '{name}': needs RESPONDENTID and CODING columns")
        coding = out[q]["coding"]
        for _, r in f.iterrows():
            if pd.isna(r["RESPONDENTID"]) or not str(r["RESPONDENTID"]).strip():
                continue
            rid = _norm_id(r["RESPONDENTID"])
            got = coding.setdefault(rid, set())
            txt = "" if pd.isna(r["CODING"]) else str(r["CODING"])
            for part in re.split(r"[\\/;,|]+", txt):
                c = _code(part)
                if c is not None:
                    got.add(c)
    return out


def import_codeframe(xlsx_path: "str | Path", data_dir: "str | Path") -> dict:
    """Ghi ``ft_codelist_<Q>.json`` và gộp ``ft_coded.csv`` từ file codeframe.

    Gọi bởi ``main`` (CLI ``surveyflow-codeframe``). Câu không có sheet
    ``-CODE`` / không có dòng coding → bỏ qua kèm warning. Code được dùng
    nhưng không có trong codelist → vẫn nhận, nhãn "Code N", kèm warning.
    Respondent có dòng nhưng CODING trống → code 99 "No answer". Nếu
    ft_coded.csv đã có: bỏ các cột ``<Q>_c*`` của câu được import, giữ cột
    câu khác, rồi outer-join theo ``resp_id``.

    Parameters
    ----------
    xlsx_path : str | Path
        Đường dẫn file codeframe .xlsx.
    data_dir : str | Path
        Thư mục ``data/`` của survey (tạo nếu chưa có), nơi ghi output.

    Returns
    -------
    dict
        ``{"ft_coded_path": str, "questions": {Q: {"respondents", "codes",
        "unknown_codes"}}}``.

    Raises
    ------
    ValueError
        Khi không tìm thấy sheet codelist nào, hoặc lỗi từ ``read_codeframe``.
    """
    data_dir = Path(data_dir)
    data_dir.mkdir(parents=True, exist_ok=True)
    cf = read_codeframe(xlsx_path)
    if not cf:
        raise ValueError(f"{xlsx_path}: no codelist sheet found")
    frames = []
    summary = {}
    for q, d in cf.items():
        if not d["coding"]:
            logger.warning("codeframe %s: no '%s-CODE' sheet / no coded rows — skipped", q, q)
            continue
        codes = dict(d["codes"])
        unknown = sorted({c for s in d["coding"].values() for c in s} - set(codes))
        for c in unknown:
            codes[c] = f"Code {c}"
        if unknown:
            logger.warning("codeframe %s: code(s) %s used but not in the codelist", q, unknown)
        blank = [rid for rid, s in d["coding"].items() if not s]
        if blank:
            codes.setdefault(NO_ANSWER, "No answer")
            for rid in blank:
                d["coding"][rid].add(NO_ANSWER)
        order = sorted(codes)
        rows = {rid: {f"{q}_c{c}": int(c in s) for c in order} for rid, s in d["coding"].items()}
        frames.append(pd.DataFrame.from_dict(rows, orient="index"))
        (data_dir / f"ft_codelist_{q}.json").write_text(json.dumps({
            "question": q, "label": d["label"],
            "codes": [{"code": c, "label": codes[c]} for c in order],
            "nets": d["nets"],
        }, ensure_ascii=False, indent=2), encoding="utf-8")
        summary[q] = {"respondents": len(rows), "codes": len(order), "unknown_codes": unknown}

    if not frames:
        raise ValueError(
            f"{xlsx_path}: no coded respondent found — every codelist sheet needs a "
            f"'<Q>-CODE' sheet with RESPONDENTID/CODING rows (found codelists: {list(cf)})")
    new = pd.concat(frames, axis=1)
    new.index.name = "resp_id"
    path = data_dir / "ft_coded.csv"
    if path.exists():
        old = pd.read_csv(path, dtype={"resp_id": str}, encoding="utf-8-sig").set_index("resp_id")
        prefixes = tuple(f"{q}_c" for q in summary)
        old = old[[c for c in old.columns if not c.startswith(prefixes)]]
        new = old.join(new, how="outer")
    new.reset_index().to_csv(path, index=False, encoding="utf-8-sig")
    logger.info("codeframe imported → %s (%s)", path, ", ".join(summary))
    return {"ft_coded_path": str(path), "questions": summary}


def main(argv: "list[str] | None" = None) -> None:
    """Entry point của CLI ``surveyflow-codeframe``.

    Cách dùng: ``surveyflow-codeframe codeframe.xlsx --data-dir
    output/SURVEY/data``. In đường dẫn ft_coded.csv và tóm tắt từng câu
    (số respondent, số code, code lạ).

    Parameters
    ----------
    argv : list[str] | None, default None
        Tham số dòng lệnh; ``None`` = lấy từ ``sys.argv``.
    """
    ap =argparse.ArgumentParser(
        prog="surveyflow-codeframe",
        description="Import a coder codeframe .xlsx into ft_coded.csv + ft_codelist_<Q>.json")
    ap.add_argument("codeframe", help="codeframe .xlsx")
    ap.add_argument("--data-dir", required=True, help="output/SURVEY/data")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    res = import_codeframe(args.codeframe, args.data_dir)
    print(f"ft_coded.csv: {res['ft_coded_path']}")
    for q, s in res["questions"].items():
        print(f"  {q}: {s['respondents']} respondents, {s['codes']} codes"
              + (f", unknown codes {s['unknown_codes']}" if s["unknown_codes"] else ""))


if __name__ == "__main__":
    main()
