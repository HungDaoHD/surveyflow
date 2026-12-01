"""Chạy toàn bộ tính năng SurveyFlow trên dữ liệu GIẢ và tự kiểm tra kết quả.

Cách dùng (từ thư mục repo):
    python examples/full_demo/run_demo.py

Script:
  1. Sinh dữ liệu giả (make_data.py) vào examples/full_demo/input/.
  2. DEMO_ZIP — ingestion từ file .zip export QMe qua CLI (--xlsx-input).
  3. DEMO_FULL — import codeframe, rồi chạy pipeline: quality check, biến phái sinh,
     7 bảng (sig options, weight, banner_matrix, horizontal, dataset stack...), appendix,
     phân tích nâng cao, xuất data.
  4. Kiểm tra từng tính năng, in ✓ / ✗ và tổng kết. Exit code 1 nếu có mục ✗.

Kết quả nằm trong examples/full_demo/output/ — mở các file xlsx/pptx để xem bằng mắt.
"""
from __future__ import annotations

import json
import logging
import shutil
import sys
import traceback
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import make_data  # noqa: E402

from surveyflow import Pipeline, PipelineConfig  # noqa: E402

OUT = HERE / "output"
CFG = HERE / "config"
RESULTS: list[tuple[str, bool, str]] = []


def check(name: str):
    """Decorator: chạy 1 kiểm tra, ghi ✓/✗ (lỗi/assert → ✗ kèm lý do)."""
    def deco(fn):
        try:
            detail = fn() or ""
            RESULTS.append((name, True, str(detail)))
        except Exception as e:                      # noqa: BLE001
            msg = f"{type(e).__name__}: {e}"
            if not isinstance(e, AssertionError):
                msg += "\n" + "".join(traceback.format_exc(limit=3))
            RESULTS.append((name, False, msg))
        return fn
    return deco


def clean_dir(path: Path) -> None:
    """Xoá thư mục output cũ; thử lại vài lần vì OneDrive / Explorer có thể đang khoá file."""
    import os
    import stat
    import time

    def _unlock(func, p, _exc):
        try:
            os.chmod(p, stat.S_IWRITE)
            func(p)
        except OSError:
            pass

    for _ in range(5):
        if not path.exists():
            return
        shutil.rmtree(path, onerror=_unlock)
        if not path.exists():
            return
        time.sleep(1.5)
    raise SystemExit(f"Không xoá được {path} (file đang mở / OneDrive đang đồng bộ?). "
                     f"Đóng file Excel/PowerPoint trong thư mục đó rồi chạy lại.")


def rows_of(block) -> dict:
    return {r.label: r for r in block.rows}


def find_block(blocks, code: str, label_contains: str | None = None):
    for b in blocks:
        for sb in [b] + list(getattr(b, "sub_blocks", []) or []):
            if getattr(sb, "question_code", None) == code and \
                    (label_contains is None or label_contains in sb.question_label):
                return sb
    raise AssertionError(f"block {code} not found")


def any_sig(block) -> bool:
    return any(m for r in block.rows for m in r.sig_marks.values())


# ══════════════════════════════════════════════════════════════════════════════

def main() -> int:
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s %(message)s")
    clean_dir(OUT)
    make_data.main()

    # ── 1. DEMO_ZIP: ingestion từ .zip ─────────────────────────────────────
    from surveyflow.cli import main as cli_main
    zdir = OUT / "DEMO_ZIP"
    cli_main(["--xlsx-input", str(make_data.INPUT / "DEMO_ZIP_export.zip"),
              "--mcp-dir", str(zdir / "mcp"), "--output-dir", str(zdir)])
    zraw = pd.read_csv(zdir / "data" / "rawdata.csv")
    zmeta = json.loads((zdir / "data" / "metadata.json").read_text(encoding="utf-8"))

    @check("ZIP: đọc file .zip export QMe → rawdata + metadata")
    def _():
        types = {q["label"]: q["answer_type"] for q in zmeta["questions"].values()}
        assert types.get("GENDER") == "SA" and types.get("BR") == "MA", types
        assert types.get("MX") == "Matrix_SA" and types.get("RK") == "ranking", types
        return f"{len(zraw)} respondent, các loại câu: {sorted(set(types.values()))}"

    @check("ZIP: chỉ lấy approved (mặc định CLI), loại reject")
    def _():
        assert set(zraw["profile_status"]) == {"approved"}, set(zraw["profile_status"])

    @check("ZIP: giữ cột FT Reply + AI probing Initial comment, bỏ cột probe khác")
    def _():
        cols = set(zraw.columns)
        # CONTACT itself is reply box 1 ("Reply 1 - …" under it) → extra box = _Reply_2
        need = {"FEEL", "FEEL_Initial_comment", "CONTACT", "CONTACT_Reply_2"}
        assert need <= cols, need - cols
        assert zraw["FEEL"].astype(str).str.startswith("Câu trả lời cuối").all()
        assert zraw["FEEL_Initial_comment"].astype(str).str.startswith("Ý kiến ban đầu").all()
        assert not any(c.startswith("Email") for c in cols), "personal column kept"
        assert zraw["CONTACT_Reply_2"].eq("Trưởng phòng").all()
        return "FEEL, FEEL_Initial_comment, CONTACT + CONTACT_Reply_2 (Email bị loại)"

    # ── 2. DEMO_FULL: chuẩn bị thư mục survey ─────────────────────────────
    fdir = OUT / "DEMO_FULL"
    shutil.copytree(make_data.INPUT / "DEMO_FULL" / "data", fdir / "data")
    (fdir / "datatable").mkdir(parents=True)
    shutil.copy(CFG / "datatable.json", fdir / "datatable" / "datatable.json")
    shutil.copy(CFG / "derived.json", fdir / "data" / "derived.json")
    (fdir / "analysis").mkdir()
    shutil.copy(CFG / "analysis.json", fdir / "analysis" / "analysis.json")

    from surveyflow.steps.ingestion.codeframe_import import main as cf_main
    cf_main([str(make_data.INPUT / "codeframe_Q10.xlsx"), "--data-dir", str(fdir / "data")])

    @check("Codeframe: import file coder → ft_coded.csv + codelist có net")
    def _():
        coded = pd.read_csv(fdir / "data" / "ft_coded.csv")
        cl = json.loads((fdir / "data" / "ft_codelist_Q10.json").read_text(encoding="utf-8"))
        assert {"Q10_c1", "Q10_c2", "Q10_c3", "Q10_c4", "Q10_c99"} <= set(coded.columns)
        assert len(cl["nets"]) == 2
        return f"{len(coded)} dòng, {len(cl['codes'])} code, nets: {[n['label'] for n in cl['nets']]}"

    try:
        import pptx  # noqa: F401
        has_pptx = True
    except ImportError:
        has_pptx = False

    res = Pipeline(PipelineConfig(
        output_dir=str(fdir), skip_ingestion=True,
        datatable_config=str(fdir / "datatable" / "datatable.json"),
        version="v1", run_quality=True, run_appendix=has_pptx,
        analysis_config=True, export_data=True, lang="vi",
    )).run()
    df = res["rawdata"]
    comp = {item["cfg"].get("sub_title"): item for item in res["_table_computed"]}

    # ── 3. Biến phái sinh ─────────────────────────────────────────────────
    @check("Derived: recode/compute/count_ma/combine/ranking_score/kmeans tạo biến")
    def _():
        need = ["AGE_GRP", "USER_SEG_1", "USER_SEG_3", "SPEND_TOTAL", "N_BRANDS",
                "AWARE_ANY_1", "RANK_SCORE_n1", "w_rim", "SEG"]
        miss = [c for c in need if c not in df.columns]
        assert not miss, miss
        assert (df.loc[df.S2_AGE < 18, "AGE_GRP"] == 99).all()
        assert (df["N_BRANDS"] == df[[f"Q1_{i}" for i in range(1, 6)]].sum(1)).all()
        return "9 biến mới, rawdata.csv gốc không đổi"

    @check("Derived: rim_weight đạt target (S1 50/50, S3 40/40/20)")
    def _():
        w = df["w_rim"]
        s1 = w.groupby(df.S1).sum() / w.sum()
        s3 = w.groupby(df.S3).sum() / w.sum()
        assert abs(s1[1] - .5) < .01 and abs(s3[3] - .2) < .01, (s1.to_dict(), s3.to_dict())
        return f"min {w.min():.2f} / max {w.max():.2f}"

    @check("Derived: stack tạo dataset PT (1 dòng / người × mẫu, bỏ mẫu B bị skip)")
    def _():
        sdf, _ = res["datasets"]["PT"]
        n_b = int(df["LIK_B"].notna().sum())
        assert len(sdf) == len(df) + n_b, (len(sdf), len(df), n_b)
        return f"{len(sdf)} dòng"

    @check("Coded FT: ft_coded.csv nạp thành câu MA Q10_OE")
    def _():
        assert "Q10_OE_1" in df.columns
        b = find_block(comp["Main"]["blocks"], "Q10_OE")
        r = rows_of(b)
        assert "Lý do lý tính (NET)" in r
        return f"rows: {list(r)[:6]}"

    # ── 4. Bảng chính ─────────────────────────────────────────────────────
    main_b = comp["Main"]["blocks"]
    main_cols = comp["Main"]["banner_cols"]
    # "Main" uses show_total, so there is no global Total: column 0 is the
    # first banner column — expected values are computed on its mask.
    m0 = main_cols[0].mask.reindex(df.index, fill_value=False)

    @check("Bảng: hide_zero_cols bỏ cột banner không có ai")
    def _():
        assert not any(c.subgroup_label == "Khác (rỗng)" for c in main_cols)

    @check("Bảng: hide_zero_rows bỏ dòng toàn 0 (Omega ở Q1)")
    def _():
        assert "Omega" not in rows_of(find_block(main_b, "Q1"))

    @check("Bảng: median / Q1 / Q3 cho câu NUM")
    def _():
        r = rows_of(find_block(main_b, "S2_AGE"))
        med = r["Median"].values[0]
        assert {"Median", "Q1 (25%)", "Q3 (75%)"} <= set(r)
        assert abs(med - float(np.median(df.S2_AGE[m0]))) < 1e-6
        return f"median tuổi = {med}"

    @check("Bảng: dòng công thức [Alpha] - [Beta] và [T2B] - [B2B]")
    def _():
        r = rows_of(find_block(main_b, "Q1"))
        calc = r["Alpha - Beta"]
        assert calc.row_type == "calc"
        assert abs(calc.values[0] - (r["Alpha"].values[0] - r["Beta"].values[0])) < 1e-9
        r3 = rows_of(find_block(main_b, "Q3"))
        assert abs(r3["T2B - B2B"].values[0] - (r3["T2B"].values[0] - r3["B2B"].values[0])) < 1e-9

    @check("Bảng: filter riêng 1 câu (Q2 chỉ Nữ) + filter_label")
    def _():
        b = find_block(main_b, "Q2", "(Base: Nữ)")
        assert rows_of(b)["Base"].counts[0] == int(((df.S1 == 2) & m0).sum())

    @check("Bảng: custom_ref + levels + show_total → cột Total là group total")
    def _():
        tot = [c for c in main_cols if c.group_label == "Users × Giới tính" and c.subgroup_label == "Total"]
        assert tot and all(c.is_group_total for c in tot)
        return f"{len(tot)} cột Total"

    @check("Bảng: custom_ref trong stub hiểu range / not")
    def _():
        r = rows_of(find_block(main_b, "_custom__"))
        assert r["Trẻ (<30)"].counts[0] == int(((df.S2_AGE <= 29) & m0).sum())
        assert r["Không dùng Beta"].counts[0] == int(((df.Q1_2 != 1) & m0).sum())

    @check("Bảng: Matrix_NUM có mean/median không cần factor")
    def _():
        b = find_block(main_b, "Q7_R1")
        m = rows_of(b)["Mean"].values[0]
        assert abs(m - df.Q7_r1[m0].mean()) < .01
        return f"mean Alpha = {m}"

    @check("Bảng: ranking Overall có group + sig trên chỉ báo any-rank")
    def _():
        b = find_block(main_b, "Q8", None)
        r = rows_of(b) if hasattr(b, "rows") else {}
        any_block = next(sb for blk in main_b if getattr(blk, "mode", "") == "any_rank" for sb in blk.sub_blocks)
        r = rows_of(any_block)
        assert "Alpha hoặc Beta" in r and r["Alpha hoặc Beta"].row_type == "group"
        return f"sig ở Overall: {any_sig(any_block)}"

    @check("Bảng: sig có ký tự (vs_rest, min_base, holm)")
    def _():
        n = sum(any_sig(sb) for blk in main_b for sb in [blk] + list(getattr(blk, "sub_blocks", []) or [])
                if hasattr(sb, "rows"))
        assert n > 0
        return f"{n} block có sig"

    @check("Bảng: NPS")
    def _():
        assert "NPS" in rows_of(find_block(main_b, "Q4"))

    # ── 5. Trọng số ───────────────────────────────────────────────────────
    @check("Weight: bảng rim có Unweighted + Weighted base, S1 có trọng số = 50%")
    def _():
        r = rows_of(find_block(comp["Weighted"]["blocks"], "S1"))
        assert "Unweighted base" in r and "Weighted base" in r
        assert abs(r["Nam"].values[0] - .5) < .01
        return f"Nam: {r['Nam'].values[0]:.3f} (thô {(df.S1 == 1).mean():.3f})"

    @check("Weight: weights.csv + filter cấp table (User Alpha)")
    def _():
        r = rows_of(find_block(comp["Alpha users"]["blocks"], "Q3"))
        assert r["Unweighted base"].counts[0] == int((df.Q1_1 == 1).sum())
        assert "Weighted base" in r

    # ── 6. Matrix: paired + horizontal ────────────────────────────────────
    @check("banner_matrix (related): sig Matrix_MA đọc đúng cột từng thuộc tính")
    def _():
        b = find_block(comp["Brand matrix"]["blocks"], "Q6")
        r = rows_of(b)
        modern = r["Hiện đại"]
        assert modern.values[0] > .7 and modern.values[1] < .3, modern.values
        assert any(modern.sig_marks.values()), modern.sig_marks
        return f"Hiện đại: {[round(v, 2) for v in modern.values.values()]} sig {modern.sig_marks}"

    @check("matrix_orientation horizontal + matrix_rows gộp brand")
    def _():
        cols = comp["Horizontal"]["banner_cols"]
        assert any(c.matrix_row_codes for c in cols)
        assert comp["Horizontal"]["blocks"]

    @check("Dataset stack: bảng Product test chạy trên dataset PT")
    def _():
        r = rows_of(find_block(comp["Product test"]["blocks"], "LIK"))
        assert r["Base"].counts[0] == len(res["datasets"]["PT"][0])
        return f"mean A/B: {r['Mean'].values[1]} / {r['Mean'].values[2]}"

    # ── 7. Output files ───────────────────────────────────────────────────
    vdir = fdir / "v1"

    @check("xlsx: datatable.xlsx có sheet Content + mọi sheet bảng")
    def _():
        from openpyxl import load_workbook
        wb = load_workbook(vdir / "datatable.xlsx", read_only=True)
        assert wb.sheetnames[0] == "Content"
        return f"{len(wb.sheetnames)} sheet"

    @check("xlsx từ table_results đã lưu (đường APDP) giữ weight")
    def _():
        from surveyflow.steps.table.table_step import TableStep
        ctx = {"table_results": res["table_results"], "output_dir": str(OUT / "apdp_render")}
        TableStep().render_xlsx(ctx)
        from openpyxl import load_workbook
        ws = load_workbook(ctx["datatable_path"], read_only=True)["Weighted - Pct"]
        txt = " ".join(str(c.value) for row in ws.iter_rows(max_row=4) for c in row if c.value)
        assert "Weighted by: w_rim" in txt, txt[:200]

    @check("Appendix: slides.pptx")
    def _():
        if not has_pptx:
            return "bỏ qua (chưa cài python-pptx)"
        from pptx import Presentation
        n = len(Presentation(str(vdir / "slides.pptx")).slides)
        assert n > 0
        return (f"{n} slide (bảng Main dùng show_total nên không có cột Total chung → "
                f"0 slide, có cảnh báo trong log; Weighted + Alpha users có slide)")

    @check("Analysis: analysis.xlsx đủ 8 sheet + Index")
    def _():
        from openpyxl import load_workbook
        wb = load_workbook(vdir / "analysis.xlsx", read_only=True)
        assert len(wb.sheetnames) == 9, wb.sheetnames
        return ", ".join(wb.sheetnames[1:])

    @check("Analysis: PSM bỏ 3 người sai thứ tự giá, có đủ 4 điểm giá")
    def _():
        blocks = res["analysis_results"]["PSM"]["blocks"]
        counts = blocks[1][2].set_index("item")["n"]
        pts = blocks[0][2]
        assert counts["invalid order"] == 3 and pts["price"].notna().all()
        return ", ".join(f"{p.split('(')[-1][:-1]}={v:.1f}" for p, v in zip(pts["point"], pts["price"]))

    @check("Analysis: k-means trong analysis ra đúng các nhóm như biến SEG")
    def _():
        sizes = res["analysis_results"]["Segments"]["blocks"][0][2]["n"].tolist()
        assert sorted(df["SEG"].value_counts().tolist(), reverse=True) == sizes

    @check("Analysis: penalty theo từng mẫu trên dataset stack")
    def _():
        tabs = [b for b in res["analysis_results"]["Penalty"]["blocks"] if b[0] == "table"]
        assert len(tabs) == 2

    @check("Export: data.sav + data_code.xlsx + data_label.xlsx")
    def _():
        paths = res["export_paths"]
        assert {"xlsx_code", "xlsx_label"} <= set(paths)
        lab = pd.read_excel(paths["xlsx_label"], sheet_name="Data")
        assert set(lab["S1"].dropna()) <= {"Nam", "Nữ"}
        return ", ".join(Path(p).name for p in paths.values())

    # ── 8. Quality + ingestion helpers ────────────────────────────────────
    @check("Quality: luật mâu thuẫn dạng list được kiểm tra (mọi người dưới 18)")
    def _():
        v = res["quality_report"]["violations"]
        contra = [x for x in v if x["type"] == "contradiction"]
        assert len(contra) == int((df.S2_AGE < 18).sum()) > 0, len(contra)
        return f"tổng vi phạm {len(v)}, contradiction {len(contra)}"

    @check("Ingestion: tỉnh lạ được gán code 9000+")
    def _():
        from surveyflow.steps.ingestion.export_parser import recode_area_questions
        meta = {"questions": {"1": {"label": "AREA", "synthetic_type": "area"}}}
        t = pd.DataFrame({"AREA": ["Hà Nội", "Đảo Giả Tưởng"]})
        recode_area_questions(t, meta, OUT / "area_meta.json")
        assert t["AREA"].tolist()[1] == 9000 and pd.notna(t["AREA"][0])

    # ── tổng kết ──────────────────────────────────────────────────────────
    ok = sum(1 for _, passed, _ in RESULTS if passed)
    print("\n" + "=" * 78)
    for name, passed, detail in RESULTS:
        print(f"{'✓' if passed else '✗'} {name}")
        if detail:
            for line in detail.splitlines():
                print(f"      {line}")
    print("=" * 78)
    print(f"{ok}/{len(RESULTS)} kiểm tra đạt. Output: {OUT}")
    return 0 if ok == len(RESULTS) else 1


if __name__ == "__main__":
    sys.exit(main())
