"""Sinh dữ liệu GIẢ cho dự án demo (không dùng data khách hàng nào).

Tạo trong ``examples/full_demo/input/``:

- ``DEMO_ZIP_export.zip``  — file export kiểu QMe (1 CSV "Question" + 1 CSV data) để thử
  ingestion qua ``--xlsx-input`` (.zip), cột FT "Reply n" và AI probing, lọc approved.
- ``DEMO_FULL/data/rawdata.csv`` + ``metadata.json`` — survey đầy đủ mọi loại câu (SA, MA,
  NUM, Matrix_SA, Matrix_MA, Matrix_NUM, ranking, multiplenumber, FT, câu product test
  A/B, câu giá PSM) kèm show_condition / contradiction cho quality check.
- ``DEMO_FULL/data/weights.csv`` — trọng số có sẵn (cột ``w_ext``) cho test ``weights.csv``.
- ``codeframe_Q10.xlsx`` — file codeframe kiểu coder cho câu mở Q10.

Chạy: ``python make_data.py`` (``run_demo.py`` tự gọi).
"""
from __future__ import annotations

import csv
import io
import json
import shutil
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
INPUT = HERE / "input"
N = 600
SEED = 7


def _i18n(vi: str, en: str | None = None) -> dict:
    return {"vi": vi, "en": en or vi}


def _choices(labels: list[str], start: int = 1) -> dict:
    return {str(i): _i18n(l) for i, l in enumerate(labels, start)}


# ══════════════════════════════════════════════════════════════════════════════
# 1. DEMO_ZIP — export QMe dạng zip (Question CSV + Data CSV)
# ══════════════════════════════════════════════════════════════════════════════

def make_zip(path: Path, n: int = 120) -> None:
    rng = np.random.default_rng(SEED)
    brands = ["Alpha", "Beta", "Gamma", "Delta"]
    q = [["Name of items", "Question type", "Question(Matrix)", "Question(Normal)",
          "1", "2", "3", "4", "5"]]
    q.append(["GENDER", "SA", "", "Giới tính", "Nam", "Nữ"])
    q.append(["REGION", "SA", "", "Khu vực", "Bắc", "Trung", "Nam"])
    for i, b in enumerate(brands, 1):
        q.append([f"BR_{i}", "MA", "", "Thương hiệu đã dùng", b])
    q.append(["SAT", "SA", "", "Mức độ hài lòng", "Rất không hài lòng", "Không hài lòng",
              "Bình thường", "Hài lòng", "Rất hài lòng"])
    for i, b in enumerate(brands[:3], 1):
        q.append([f"MX_{i}", "SA", "Đánh giá từng thương hiệu", b, "1 điểm", "2 điểm",
                  "3 điểm", "4 điểm", "5 điểm"])
    for i in range(1, 4):
        q.append([f"RK_{i}", "RANKING", "", f"Xếp hạng {i}", *brands])
    q.append(["FEEL", "FT", "", "Cảm nhận về sản phẩm"])
    q.append(["CONTACT", "FT", "", "Thông tin công ty"])

    header = ["Approve", "Reject", "ID", "Date", "GENDER", "REGION",
              "BR_1", "BR_2", "BR_3", "BR_4", "SAT", "MX_1", "MX_2", "MX_3",
              "RK_1", "RK_2", "RK_3",
              "FEEL", "", "", "", "",            # AI probing group
              "CONTACT", "",                      # FT with 2 reply boxes
              "Email", ""]                        # personal column with a reply
    sub = [""] * len(header)
    kind = [""] * len(header)
    j = header.index("FEEL")
    kind[j:j + 5] = ["Content", "Initial questionnaire", "Initial comment",
                     "Probing questionnaire - 1", "Comment from respondent - 1"]
    j = header.index("CONTACT")
    sub[j:j + 2] = ["Reply 1 - Tên công ty", "Reply 2 - Chức vụ"]
    j = header.index("Email")
    sub[j:j + 2] = ["Reply 1 - Email", "Reply 2 - Ghi chú"]

    rows = [["DEMO_ZIP — dữ liệu giả"], [], header, sub, kind]
    for k in range(n):
        status = rng.choice(["approve", "pending", "reject"], p=[.75, .15, .10])
        ma = (rng.random(4) < [.7, .5, .4, .2]).astype(int)
        if ma.sum() == 0:
            ma[0] = 1
        rk = rng.permutation(4)[:3] + 1
        rows.append([
            "x" if status == "approve" else "", "x" if status == "reject" else "",
            f"9000_{k + 1}", "2026-11-01",
            int(rng.integers(1, 3)), int(rng.integers(1, 4)),
            *[int(v) if v else "" for v in ma],
            int(rng.integers(1, 6)),
            *[int(rng.integers(1, 6)) for _ in range(3)],
            *[int(v) for v in rk],
            f"Câu trả lời cuối {k}", "Bạn thấy thế nào?", f"Ý kiến ban đầu {k}",
            "Vì sao?", f"Trả lời probe {k}",
            f"Công ty {k}", "Trưởng phòng",
            f"user{k}@example.com", "",
        ])

    def _csv(rws) -> str:
        buf = io.StringIO()
        csv.writer(buf).writerows(rws)
        return buf.getvalue()

    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("Questions_DEMO.csv", "﻿" + _csv(q))
        zf.writestr("Data_DEMO.csv", "﻿" + _csv(rows))


# ══════════════════════════════════════════════════════════════════════════════
# 2. DEMO_FULL — rawdata.csv + metadata.json trực tiếp (mọi loại câu)
# ══════════════════════════════════════════════════════════════════════════════

BRANDS = ["Alpha", "Beta", "Gamma", "Delta", "Omega"]
ATTRS = ["Hiện đại", "Giá tốt", "Chất lượng", "Đáng tin"]


def make_full(data_dir: Path) -> None:
    rng = np.random.default_rng(SEED + 1)
    n = N
    d: dict[str, np.ndarray | list] = {}
    d["task_id"] = [f"t{i:04d}" for i in range(1, n + 1)]
    d["profile_status"] = ["approved"] * n
    gender = rng.choice([1, 2], n, p=[.65, .35])          # skewed → rim weighting matters
    d["S1"] = gender
    age = np.clip(rng.normal(34, 10, n).round(), 16, 70)
    age[:3] = [15, 16, 17]                                # under 18 → contradiction rule
    d["S2_AGE"] = age
    region = rng.choice([1, 2, 3], n, p=[.4, .45, .15])
    d["S3"] = region
    income = rng.integers(1, 6, n)
    d["S4"] = income

    # Q1 brands used (MA) — Alpha more used by men
    p_use = np.array([.75, .55, .40, .30, .02])
    q1 = (rng.random((n, 5)) < p_use).astype(float)
    q1[gender == 1, 0] = (rng.random((gender == 1).sum()) < .9)
    q1[:, 4] = 0                                          # Omega never used → hide_zero_rows
    none = q1.sum(1) == 0
    q1[none, 1] = 1
    for i in range(5):
        d[f"Q1_{i + 1}"] = q1[:, i]
    # Q2 most often (SA, shown only to users of ≥1 brand — everyone here)
    d["Q2"] = np.array([rng.choice(np.flatnonzero(r) + 1) for r in q1])
    # Q3 satisfaction 1-5 ; Q4 recommend 0-10
    d["Q3"] = np.clip(np.round(rng.normal(3.6, 1, n) + (gender == 1) * .4), 1, 5)
    d["Q4"] = np.clip(np.round(rng.normal(7, 2, n)), 0, 10)
    # Q5 Matrix_SA satisfaction per brand (rows 1..3) ; Q7 Matrix_NUM spend per brand
    for r in range(1, 4):
        d[f"Q5_r{r}"] = np.clip(np.round(rng.normal(3 + .4 * (r == 1), 1, n)), 1, 5)
        d[f"Q7_r{r}"] = np.round(rng.gamma(2, 50 + 30 * r, n))
    # Q6 Matrix_MA brand image (rows 1..3 × attributes 1..4); brand 1 = modern
    for r in range(1, 4):
        p = np.array([.8 if r == 1 else .2, .3 + .2 * (r == 2), .5, .4])
        m = (rng.random((n, 4)) < p).astype(float)
        for a in range(4):
            d[f"Q6_r{r}_{a + 1}"] = m[:, a]
    # Q8 ranking top 3 of 5 brands
    rk = np.array([rng.permutation(5)[:3] + 1 for _ in range(n)], dtype=float)
    rk[gender == 2, 1] = np.where(rk[gender == 2, 0] == 3, 4, 3)   # women rank Gamma 2nd
    for i in range(3):
        d[f"Q8_{i + 1}"] = rk[:, i]
    # Q9 multiplenumber budget split over 3 categories (sum 100)
    split = rng.dirichlet([3, 2, 1], n) * 100
    for i in range(3):
        d[f"Q9_n{i + 1}"] = np.round(split[:, i], 1)
    # Q10 open end
    reasons = ["Giá rẻ", "Ngon", "Tiện lợi", "Bạn bè giới thiệu", ""]
    d["Q10"] = [reasons[i] for i in rng.integers(0, 5, n)]
    # product test A/B: liking 1-5 and JAR 1-5 (3 = just about right)
    for p, shift in (("A", .3), ("B", -.3)):
        jar = np.clip(np.round(rng.normal(3 + shift, 1, n)), 1, 5)
        lik = np.clip(np.round(4 - np.abs(jar - 3) * .8 + rng.normal(0, .6, n)), 1, 5)
        d[f"JAR_{p}"] = jar
        d[f"LIK_{p}"] = lik
    d["LIK_B"] = np.where(rng.random(n) < .1, np.nan, d["LIK_B"])   # some skipped B
    d["JAR_B"] = np.where(np.isnan(d["LIK_B"]), np.nan, d["JAR_B"])
    # overall liking 1-9 driven by attributes A1..A4 (1-5)
    attrs = np.clip(np.round(rng.normal(3.5, 1, (n, 4))), 1, 5)
    for i in range(4):
        d[f"A{i + 1}"] = attrs[:, i]
    d["OL"] = np.clip(np.round(1 + attrs @ np.array([.8, .5, .2, .05]) + rng.normal(0, .7, n)), 1, 9)
    # PSM prices (ordered), 3 invalid rows
    base = rng.choice([8, 10, 12, 15], n)
    d["P1"] = base
    d["P2"] = base + rng.choice([2, 3, 5], n)
    d["P3"] = d["P2"] + rng.choice([3, 5, 8], n)
    d["P4"] = d["P3"] + rng.choice([3, 5, 10], n)
    d["P2"][:3] = 1                                        # cheap < too_cheap → invalid

    df = pd.DataFrame(d)
    data_dir.mkdir(parents=True, exist_ok=True)
    df.to_csv(data_dir / "rawdata.csv", index=False, encoding="utf-8-sig")

    # ── metadata ──────────────────────────────────────────────────────────
    pos = iter(range(1, 1000))
    qs: dict[str, dict] = {}

    def add(label, atype, text, cols, choices=None, **extra):
        qs[str(1000 + len(qs))] = {
            "label": label, "answer_type": atype, "position": next(pos),
            "question_i18n": _i18n(text), "title_i18n": None,
            "choices_i18n": choices or {}, "rawdata_columns": cols, **extra}

    scale5 = _choices(["Rất không hài lòng", "Không hài lòng", "Bình thường", "Hài lòng", "Rất hài lòng"])
    add("S1", "SA", "Giới tính", ["S1"], _choices(["Nam", "Nữ"]), scale_class="Nominal")
    add("S2_AGE", "NUM", "Tuổi", ["S2_AGE"])
    add("S3", "SA", "Khu vực", ["S3"], _choices(["Hà Nội", "TP.HCM", "Đà Nẵng"]), scale_class="Nominal")
    add("S4", "SA", "Thu nhập", ["S4"], _choices(["<5tr", "5-10tr", "10-15tr", "15-25tr", "25tr+"]),
        scale_class="Ordinal")
    add("Q1", "MA", "Thương hiệu đã dùng", [f"Q1_{i}" for i in range(1, 6)], _choices(BRANDS))
    add("Q2", "SA", "Thương hiệu dùng thường xuyên nhất", ["Q2"], _choices(BRANDS),
        scale_class="Nominal",
        show_condition={"question": "Q1", "operator": "in", "codes": [1, 2, 3, 4, 5]})
    add("Q3", "SA", "Mức độ hài lòng chung", ["Q3"], scale5, scale_class="Ordinal",
        contradiction_settings={"rules": [           # list-shaped rules (implicit AND)
            {"question": "S2_AGE", "operator": "less", "value": 18},
            {"question": "Q3", "operator": "in", "codes": [1, 2, 3, 4, 5]}]})
    add("Q4", "SA", "Khả năng giới thiệu (0-10)", ["Q4"], _choices([str(i) for i in range(11)], 0),
        scale_class="Ordinal")
    rows3 = _choices(BRANDS[:3])
    add("Q5", "Matrix_SA", "Hài lòng với từng thương hiệu", [f"Q5_r{r}" for r in range(1, 4)],
        {"rows": rows3, "columns": scale5}, scale_class="Ordinal",
        sub_questions={f"Q5_r{r}": {"label": f"Q5_r{r}", "row_index": r, "row_label": BRANDS[r - 1],
                                    "rawdata_columns": [f"Q5_r{r}"], "scale_class": "Ordinal"}
                       for r in range(1, 4)})
    add("Q6", "Matrix_MA", "Hình ảnh thương hiệu",
        [f"Q6_r{r}_{a}" for r in range(1, 4) for a in range(1, 5)],
        {"rows": rows3, "columns": _choices(ATTRS)},
        sub_questions={f"Q6_r{r}": {"label": f"Q6_r{r}", "row_index": r, "row_label": BRANDS[r - 1],
                                    "rawdata_columns": [f"Q6_r{r}_{a}" for a in range(1, 5)]}
                       for r in range(1, 4)})
    add("Q7", "Matrix_NUM", "Chi tiêu cho từng thương hiệu (nghìn đồng)", [f"Q7_r{r}" for r in range(1, 4)],
        {"rows": rows3},
        sub_questions={f"Q7_r{r}": {"label": f"Q7_r{r}", "row_index": r, "row_label": BRANDS[r - 1],
                                    "rawdata_columns": [f"Q7_r{r}"]} for r in range(1, 4)})
    add("Q8", "ranking", "Xếp hạng 3 thương hiệu yêu thích", [f"Q8_{i}" for i in range(1, 4)],
        _choices(BRANDS))
    add("Q9", "multiplenumber", "Phân bổ ngân sách (%)", [f"Q9_n{i}" for i in range(1, 4)],
        _choices(["Ăn uống", "Đi lại", "Giải trí"]))
    add("Q10", "FT", "Lý do chọn thương hiệu", ["Q10"])
    for p in ("A", "B"):
        add(f"LIK_{p}", "SA", f"Mức độ thích mẫu {p}", [f"LIK_{p}"], _choices(
            ["Rất không thích", "Không thích", "Bình thường", "Thích", "Rất thích"]), scale_class="Ordinal")
        add(f"JAR_{p}", "SA", f"Độ ngọt mẫu {p}", [f"JAR_{p}"], _choices(
            ["Quá nhạt", "Hơi nhạt", "Vừa", "Hơi ngọt", "Quá ngọt"]), scale_class="Ordinal")
    for i in range(1, 5):
        add(f"A{i}", "SA", f"Đánh giá thuộc tính {i}", [f"A{i}"], scale5, scale_class="Ordinal")
    add("OL", "SA", "Mức độ thích tổng thể (1-9)", ["OL"], _choices([str(i) for i in range(1, 10)]),
        scale_class="Ordinal")
    for i, t in enumerate(["Quá rẻ", "Rẻ", "Đắt", "Quá đắt"], 1):
        add(f"P{i}", "NUM", f"Giá {t}", [f"P{i}"])

    meta = {"survey_id": 0, "title": "DEMO_FULL (dữ liệu giả)", "questions": qs}
    (data_dir / "metadata.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

    # external weights: up-weight women
    w = np.where(gender == 2, 1.6, 0.7)
    pd.DataFrame({"task_id": d["task_id"], "w_ext": w}).to_csv(data_dir / "weights.csv", index=False)
    return df


def make_codeframe(path: Path, task_ids: list[str], answers: list[str]) -> None:
    """Codeframe kiểu coder cho Q10: codelist (có 1 net) + sheet Q10-CODE."""
    codes = {"Giá rẻ": "1", "Ngon": "2", "Tiện lợi": "3", "Bạn bè giới thiệu": "4"}
    code_rows = [["", "", "", "", ""], ["RESPONDENTID", "COLUMN NAME", "VERBATIM", "CODING", "FW CHECK"]]
    for tid, a in zip(task_ids, answers):
        c = codes.get(a, "")
        if a == "Ngon":
            c = "2\\3"                               # multi-code
        code_rows.append([tid, "Q10_Y1", a, c, ""])
    with pd.ExcelWriter(path) as xw:
        pd.DataFrame([["Q10", "Lý do chọn thương hiệu"], [None, None],
                      ["CODE", "LABEL VNI", "LABEL ENG", "RECODE", "NOTES"],
                      [None, "Lý do lý tính (NET)", None, None, None],
                      [1, "Giá rẻ", "Cheap", None, None],
                      [3, "Tiện lợi", "Convenient", None, None],
                      [None, "Lý do cảm tính (NET)", None, None, None],
                      [2, "Ngon", "Tasty", None, None],
                      [4, "Bạn bè giới thiệu", "Friends", None, None],
                      ]).to_excel(xw, sheet_name="Q10", header=False, index=False)
        pd.DataFrame(code_rows).to_excel(xw, sheet_name="Q10-CODE", header=False, index=False)


def main() -> None:
    if INPUT.exists():
        shutil.rmtree(INPUT, ignore_errors=True)
    make_zip(INPUT / "DEMO_ZIP_export.zip")
    df = make_full(INPUT / "DEMO_FULL" / "data")
    make_codeframe(INPUT / "codeframe_Q10.xlsx", list(df["task_id"]), list(df["Q10"]))
    print(f"Dữ liệu giả đã tạo trong {INPUT}")


if __name__ == "__main__":
    main()
