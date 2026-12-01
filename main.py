"""
main.py — ví dụ chạy SurveyFlow bằng Python (không cần Claude).

Cách dùng:
  1. Sửa phần CẤU HÌNH bên dưới (tên survey, version, bật/tắt từng bước).
  2. Chạy:  python main.py

Script làm theo đúng quy trình chuẩn trong README.md:
  - Chưa có data/rawdata.csv (hoặc FORCE_INGESTION = True)
        → ingestion từ mcp/definition.json + mcp/data_export.csv
          (hoặc từ file .xlsx 2 sheet / .zip export QMe nếu đặt XLSX_INPUT).
  - Đã có data/ → bỏ qua ingestion, chạy bảng theo datatable/datatable.json.
  - Tuỳ chọn: quality check, appendix PowerPoint, phân tích nâng cao, xuất data.

Biến phái sinh (data/derived.json) và câu mở đã code (data/ft_coded.csv) được áp
tự động nếu các file đó tồn tại.

⚠️ Thư mục output/ chứa data respondent — không gửi ra ngoài.
"""
from __future__ import annotations

import logging
import sys
from pathlib import Path

from surveyflow import Pipeline, PipelineConfig

# ══════════════════════════════════════════════════════════════════════════════
#  CẤU HÌNH  ← chỉnh tại đây
# ══════════════════════════════════════════════════════════════════════════════

SURVEY_DIR      = Path("output") / "VN9xxx - Ten survey"   # thư mục survey
VERSION         = "v1"            # thư mục kết quả: output/<survey>/v1/

# Ingestion
FORCE_INGESTION = False           # True = đọc lại data từ mcp/ (sau khi fetch data mới)
XLSX_INPUT      = None            # VD "VN9xxx.xlsx" hoặc "VN9xxx.zip" (thay cho mcp/ có sẵn)
PROFILE_STATUS  = ["approved"]    # thêm "pending" nếu cần

# Các bước
RUN_QUALITY     = False           # quality check → output/<survey>/quality/
RUN_TABLE       = True            # bảng → v1/datatable.xlsx + chart_data.json
RUN_APPENDIX    = False           # slides.pptx (cần: pip install "surveyflow[pptx]")
RUN_ANALYSIS    = False           # analysis/analysis.json → v1/analysis.xlsx
EXPORT_DATA     = False           # v1/data.sav + data_code.xlsx + data_label.xlsx
LANG            = "vi"            # ngôn ngữ nhãn: "vi" | "en"

# ══════════════════════════════════════════════════════════════════════════════


def load_ingestion_input(survey_dir: Path) -> dict:
    """Chuẩn bị ``definition`` + ``export_df`` cho ingestion (từ mcp/ hoặc file .xlsx / .zip).

    Được ``main()`` gọi khi cần ingestion (chưa có data/rawdata.csv hoặc
    ``FORCE_INGESTION = True``). Nếu biến cấu hình ``XLSX_INPUT`` có giá trị thì trước
    tiên convert file .xlsx 2 sheet / .zip export QMe thành ``mcp/definition.json`` +
    ``mcp/data_export.csv`` (in các cảnh báo của converter ra log), sau đó đọc 2 file
    này từ ``{survey_dir}/mcp/``.

    Parameters
    ----------
    survey_dir : Path
        Thư mục survey, VD ``output/VN9xxx - Ten survey`` (chứa thư mục ``mcp/``).

    Returns
    -------
    dict
        ``{"definition": dict, "export_df": pandas.DataFrame}`` — truyền thẳng vào
        ``PipelineConfig(**...)``.

    Raises
    ------
    SystemExit
        Khi thiếu ``mcp/definition.json`` hoặc ``mcp/data_export.csv`` (qua ``sys.exit``).
    """
    import json

    from surveyflow.steps.ingestion.export_parser import parse_export_csv

    mcp_dir = survey_dir / "mcp"
    if XLSX_INPUT:
        from surveyflow.steps.ingestion.flat_xlsx_import import convert_xlsx_to_mcp
        res = convert_xlsx_to_mcp(XLSX_INPUT, mcp_dir)
        for w in res["warnings"]:                     # luôn đọc lại các cảnh báo này
            logging.warning("  %s", w)

    def_path = mcp_dir / "definition.json"
    csv_path = mcp_dir / "data_export.csv"
    for p in (def_path, csv_path):
        if not p.exists():
            sys.exit(f"Không tìm thấy {p} — lấy data từ QMe trước (hoặc đặt XLSX_INPUT).")
    definition = json.loads(def_path.read_text(encoding="utf-8"))
    return {"definition": definition, "export_df": parse_export_csv(csv_path)}


def main() -> None:
    """Chạy pipeline theo các biến CẤU HÌNH ở đầu file và in đường dẫn kết quả.

    Gọi khi chạy ``python main.py``. Tự quyết định có cần ingestion không (chưa có
    ``data/rawdata.csv`` hoặc ``FORCE_INGESTION``), chỉ bật bước bảng khi
    ``RUN_TABLE`` và đã có ``datatable/datatable.json`` (không có → chỉ ingestion, log
    warning), dựng ``PipelineConfig`` rồi ``Pipeline(config).run()``; cuối cùng in các
    key output có trong kết quả (``rawdata_path``, ``metadata_path``,
    ``quality_report_path``, ``datatable_path``, ``chart_data_path``, ``slides_path``,
    ``analysis_path``, ``export_paths``).

    Returns
    -------
    None

    Raises
    ------
    SystemExit
        Khi ``RUN_ANALYSIS = True`` nhưng chưa có ``analysis/analysis.json``, hoặc khi
        ``load_ingestion_input`` thiếu file input.
    """
    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(message)s", datefmt="%H:%M:%S")

    survey_dir = SURVEY_DIR
    data_dir = survey_dir / "data"
    datatable = survey_dir / "datatable" / "datatable.json"
    analysis = survey_dir / "analysis" / "analysis.json"

    need_ingestion = FORCE_INGESTION or not (data_dir / "rawdata.csv").exists()
    source = load_ingestion_input(survey_dir) if need_ingestion else {}

    if RUN_TABLE and not datatable.exists():
        logging.warning("Chưa có %s — chỉ chạy ingestion. Tạo datatable.json rồi chạy lại.", datatable)
    if RUN_ANALYSIS and not analysis.exists():
        sys.exit(f"RUN_ANALYSIS = True nhưng chưa có {analysis}")

    config = PipelineConfig(
        **source,
        output_dir       = str(survey_dir),
        data_dir         = str(data_dir),
        skip_ingestion   = not need_ingestion,
        profile_status   = PROFILE_STATUS,
        datatable_config = str(datatable) if RUN_TABLE and datatable.exists() else None,
        version          = VERSION,
        run_quality      = RUN_QUALITY,
        run_appendix     = RUN_APPENDIX,
        analysis_config  = str(analysis) if RUN_ANALYSIS else None,
        export_data      = EXPORT_DATA,
        lang             = LANG,
    )
    result = Pipeline(config).run()

    print("\n--- Kết quả ---")
    for key, name in (
        ("rawdata_path",        "rawdata"),
        ("metadata_path",       "metadata"),
        ("quality_report_path", "quality"),
        ("datatable_path",      "datatable"),
        ("chart_data_path",     "chart_data"),
        ("slides_path",         "appendix"),
        ("analysis_path",       "analysis"),
    ):
        if result.get(key):
            print(f"  {name:<11}: {result[key]}")
    for path in (result.get("export_paths") or {}).values():
        print(f"  {'export':<11}: {path}")


if __name__ == "__main__":
    main()
