"""Cấu hình cho 1 lần chạy pipeline SurveyFlow.

Định nghĩa ``PipelineConfig`` — dataclass là API công khai chính để nhân viên khai báo
input (definition + data), thư mục output, version và các bước tuỳ chọn (quality,
table, appendix, export, analysis) trước khi gọi ``Pipeline(config).run()``.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Optional


@dataclass
class PipelineConfig:
    """Cấu hình cho 1 lần chạy pipeline SurveyFlow.

    Tạo 1 instance rồi truyền vào ``Pipeline(config)``; ``Pipeline.run`` đọc các field
    dưới đây để quyết định chạy step nào. CLI ``surveyflow-run`` (``cli.main``) cũng
    dựng ``PipelineConfig`` từ các tham số dòng lệnh. Mọi field đều có giá trị mặc
    định nên chỉ cần khai báo field cần đổi.

    Attributes
    ----------
    definition : dict | None
        Response thô của ``get_survey_definition`` (nội dung ``mcp/definition.json``).
        Mặc định ``None``. Bắt buộc khi ``skip_ingestion=False`` và khi
        ``metadata_only=True`` (thiếu → ``Pipeline.run`` raise ``ValueError``).
    rows_pages : list[dict] | None
        Danh sách các trang response thô của ``get_survey_rows`` (chế độ cũ, file
        ``rows_page_*.json``). Mặc định ``None``. Khi ``skip_ingestion=False`` cần có
        ``rows_pages`` HOẶC ``export_df`` (thiếu cả hai → ``ValueError``).
    export_df : pandas.DataFrame | None
        DataFrame trả về từ ``parse_export_csv(data_export.csv)`` (chế độ mới,
        ``prepare_survey_data_file``). Mặc định ``None``. Dùng thay cho ``rows_pages``;
        nếu có thì IngestionStep ưu tiên chế độ export.
    output_dir : str
        Thư mục output gốc của survey (VD ``"output/VN9xxx"``). Mặc định ``"."``.
        Bên trong sẽ tạo ``data/`` (nếu ``data_dir`` không set) và thư mục version
        ``{output_dir}/{version}/`` chứa datatable.xlsx, chart_data.json, slides.pptx,
        analysis.xlsx, file export.
    data_dir : str | None
        Thư mục chứa rawdata.csv + metadata.json (sinh 1 lần, dùng lại cho các
        version sau). Mặc định ``None`` → ``{output_dir}/data``. Cũng là nơi đọc
        ``derived.json``, ``ft_coded.csv``, ``weights.csv``.
    skip_ingestion : bool
        ``True`` → bỏ qua ingestion, đọc rawdata.csv + metadata.json có sẵn trong
        ``data_dir`` (không có rawdata.csv → ``FileNotFoundError``). ``False`` (mặc
        định) → chạy ingestion và ghi đè vào ``data_dir``. Dùng ``True`` khi chỉ sửa
        datatable.json và chạy lại bảng.
    skip_render : bool
        ``True`` → chỉ tính toán bảng (``TableStep.compute``), không ghi
        datatable.xlsx / chart_data.json và không ghi ``rawdata_derived.csv``.
        Mặc định ``False``. Dùng khi chỉ cần kết quả trong bộ nhớ (VD test, preview).
    profile_status : list[str]
        Lọc respondent theo trạng thái profile khi ingestion. Giá trị hợp lệ:
        ``"pending"``, ``"approved"``, ``"rejected"``, ``"screen_out"`` (so sánh
        không phân biệt hoa/thường ở chế độ export). Mặc định
        ``["approved", "pending"]``. List rỗng ``[]`` = không lọc (giữ mọi trạng
        thái). Lưu ý: CLI ``surveyflow-run`` có mặc định riêng là ``approved``.
    datatable_config : str | dict | list | None
        Đường dẫn tới datatable.json HOẶC nội dung đã parse (dict/list). Mặc định
        ``None``. Khi có giá trị → chạy TableStep, sinh datatable.xlsx +
        chart_data.json trong thư mục version. ``None`` → chỉ sinh rawdata.csv +
        metadata.json (ingestion-only). Đường dẫn không tồn tại → ``FileNotFoundError``.
    version : str | None
        Tên thư mục version cho output. Có giá trị (VD ``"v1"``, ``"v2"``) →
        output vào ``{output_dir}/v1/``. ``None`` (mặc định) → tự sinh thư mục theo
        timestamp, VD ``{output_dir}/20260408_091623/``.
    table_indices : list[int] | None
        Chỉ chạy các table item có index liệt kê trong mảng datatable.json (VD
        ``[0, 2]`` = chỉ table 0 và 2). Mặc định ``None`` = chạy tất cả table.
    run_quality : bool
        ``True`` → chạy QualityStep sau ingestion (kiểm show_condition +
        contradiction, ghi ``quality/quality_report.json`` +
        ``quality/flagged_profiles.csv``). Mặc định ``False``.
    run_appendix : bool
        ``True`` → chạy AppendixStep sau bước table, sinh ``slides.pptx`` từ
        chart_data.json (cần ``python-pptx``). Mặc định ``False``. Bị bỏ qua (kèm
        warning) nếu bước table không sinh chart_data.json.
    lang : str
        Ngôn ngữ hiển thị nhãn trong bảng/analysis/export: ``"vi"`` (mặc định),
        ``"en"``, ... (theo các ngôn ngữ có trong ``*_i18n`` của metadata).
    metadata_only : bool
        ``True`` → chỉ parse ``definition`` → ghi metadata.json rồi dừng (không cần
        rawdata/data_export.csv); nếu rawdata.csv đã có thì annotate thêm
        ``rawdata_columns``. Mặc định ``False``. Dùng để xem nhanh danh sách câu hỏi
        trước khi fetch data.
    derived_config : str | list | None
        Cấu hình biến phái sinh (derived variables), áp dụng trong bộ nhớ trước
        bước table/export/analysis. ``None`` (mặc định) → dùng
        ``{data_dir}/derived.json`` nếu file tồn tại; đường dẫn (str) hoặc list định
        nghĩa → dùng đúng cấu hình đó.
    skip_derived : bool
        ``True`` → bỏ qua hoàn toàn derived.json và ft_coded.csv. Mặc định ``False``.
    export_data : bool
        ``True`` → ghi ``data.sav`` + ``data_code.xlsx`` + ``data_label.xlsx`` vào
        thư mục version (gồm cả biến derived và FT đã code; ``.sav`` cần
        ``pyreadstat``). Mặc định ``False``.
    analysis_config : str | list | bool | None
        Cấu hình phân tích nâng cao → ``{version}/analysis.xlsx``. ``None``/``False``
        (mặc định) = tắt; đường dẫn (str) hoặc list = dùng cấu hình đó; ``True`` =
        đọc ``{output_dir}/analysis/analysis.json`` (không tồn tại →
        ``FileNotFoundError``).
    """

    definition:       Optional[dict]       = None
    rows_pages:       Optional[list[dict]] = None
    export_df:        Optional[Any]        = None   # pd.DataFrame from parse_export_csv
    output_dir:       str                  = "."
    data_dir:         Optional[str]        = None
    skip_ingestion:   bool                 = False
    skip_render:      bool                 = False  # True → compute only, no xlsx output
    profile_status:   list[str]            = field(default_factory=lambda: ["approved", "pending"])
    datatable_config: Optional[str | dict] = None
    version:          Optional[str]        = None
    table_indices:    Optional[list[int]]  = None   # None = all tables; [0,2] = only table 0 and 2
    run_quality:      bool                 = False  # True → run QualityStep after ingestion
    run_appendix:     bool                 = False  # True → run AppendixStep after table (generates slides.pptx)
    lang:             str                  = "vi"   # Display language for table labels ("vi" | "en" | ...)
    metadata_only:    bool                 = False  # True → parse definition → save metadata.json only (no rawdata needed)
    # Derived variables applied in memory before the table step.
    # None → use {data_dir}/derived.json when it exists; path or list → that config.
    derived_config:   Optional[str | list] = None
    skip_derived:     bool                 = False  # True → ignore derived.json and ft_coded.csv
    export_data:      bool                 = False  # True → write data.sav + data_code.xlsx + data_label.xlsx to vX/
    # Advanced analysis → vX/analysis.xlsx. None = off; path or list = that config;
    # True = {output_dir}/analysis/analysis.json.
    analysis_config:  Optional[str | list | bool] = None
