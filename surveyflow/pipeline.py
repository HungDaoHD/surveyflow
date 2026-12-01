"""Pipeline của SurveyFlow — điều phối các step Ingestion → Quality → Table → Appendix.

Module định nghĩa class ``Pipeline``: nhận 1 ``PipelineConfig``, dựng dict ``context``
dùng chung rồi lần lượt gọi IngestionStep (hoặc đọc data có sẵn), QualityStep (tuỳ
chọn), áp biến derived/FT coded, analysis, export data, TableStep và AppendixStep.
Đây là entry point Python chính (CLI ``surveyflow-run`` cũng gọi qua class này).
"""
from __future__ import annotations

import json
import logging
from datetime import datetime
from pathlib import Path

import pandas as pd

from surveyflow.core.config import PipelineConfig
from surveyflow.steps.ingestion.ingestion_step import IngestionStep
from surveyflow.steps.table.table_step import TableStep

logger = logging.getLogger(__name__)


class Pipeline:
    """Chạy toàn bộ pipeline xử lý dữ liệu khảo sát theo 1 ``PipelineConfig``.

    Tạo ``Pipeline(config)`` rồi gọi ``run()``; kết quả là dict context chứa
    DataFrame/metadata và đường dẫn các file output.

    Folder layout (cấu trúc thư mục)
    --------------------------------
    output_dir/
    ├── data/           ← rawdata.csv + metadata.json (sinh 1 lần từ mcp/)
    ├── datatable/      ← datatable.json (do Claude quản lý)
    ├── v1/             ← datatable.xlsx (+ chart_data.json, slides.pptx, ...)
    └── v2/

    Parameters
    ----------
    config : PipelineConfig
        Cấu hình của lần chạy (xem ``PipelineConfig`` để biết ý nghĩa từng field).

    Usage — chạy lần đầu (ingestion + table)
    ----------------------------------------
    >>> pipeline = Pipeline(PipelineConfig(
    ...     definition       = definition,
    ...     rows_pages       = rows_pages,
    ...     output_dir       = "output/VN9xxx",
    ...     datatable_config = "output/VN9xxx/datatable/datatable.json",
    ...     version          = "v1",
    ... ))
    >>> result = pipeline.run()

    Usage — chỉ chạy bảng (data đã có sẵn)
    --------------------------------------
    >>> pipeline = Pipeline(PipelineConfig(
    ...     output_dir       = "output/VN9xxx",
    ...     skip_ingestion   = True,
    ...     datatable_config = "output/VN9xxx/datatable/datatable.json",
    ...     version          = "v2",
    ... ))
    >>> result = pipeline.run()
    """

    def __init__(self, config: PipelineConfig) -> None:
        """Khởi tạo pipeline, chỉ lưu lại cấu hình (chưa chạy gì).

        Parameters
        ----------
        config : PipelineConfig
            Cấu hình của lần chạy, lưu vào ``self.config`` để ``run()`` sử dụng.
        """
        self.config = config

    # ── public ────────────────────────────────────────────────────────────────

    def run(self) -> dict:
        """Thực thi các step của pipeline và trả về dict context cuối cùng.

        Thứ tự xử lý:

        1. Xác định ``version`` (``config.version`` hoặc timestamp
           ``YYYYMMDD_HHMMSS``), ``data_dir`` (mặc định ``{output_dir}/data``) và
           thư mục version ``{output_dir}/{version}``; dựng context ban đầu với các
           key ``definition``, ``rows_pages``, ``export_df``, ``data_dir``,
           ``output_dir`` (= thư mục version), ``profile_status``, ``skip_render``,
           ``table_indices``, ``version``, ``lang``.
        2. ``metadata_only=True`` → parse definition, ghi ``metadata.json`` (annotate
           ``rawdata_columns`` nếu rawdata.csv đã có), ghi ``metadata`` +
           ``metadata_path`` vào context rồi trả về ngay.
        3. Ingestion: ``skip_ingestion=False`` → ``IngestionStep().run`` (ghi
           ``rawdata``, ``metadata``, ``rawdata_path``, ``metadata_path``);
           ngược lại đọc rawdata.csv + metadata.json có sẵn trong ``data_dir`` và
           ghi cùng 4 key đó.
        4. ``run_quality`` → ghi ``base_output_dir`` rồi gọi ``QualityStep().run``
           (ghi ``quality_report``, ``quality_dir``, ``quality_report_path``,
           ``quality_csv_path``).
        5. Nếu có table / export / analysis → ``_apply_derived`` (có thể thay
           ``rawdata``/``metadata`` trong context, ghi ``datasets`` và
           ``rawdata_derived_path``).
        6. ``analysis_config`` → chạy phân tích, ghi ``analysis_results`` +
           ``analysis_path`` (``{version}/analysis.xlsx``).
        7. ``export_data`` → ghi ``export_paths`` (dict đường dẫn .sav/.xlsx).
        8. ``datatable_config`` khác None → ghi ``df`` + ``datatable_config`` rồi
           ``TableStep.compute`` (ghi ``table_results``, ``_table_computed``,
           ``_custom_defs``); nếu không ``skip_render`` thì ``render_xlsx`` (ghi
           ``datatable_path``) và ``render_chart_data`` (ghi ``chart_data_path``).
        9. ``run_appendix`` → ``AppendixStep().run`` (ghi ``slides_path``) nếu đã có
           ``chart_data_path``; không có thì chỉ log warning và bỏ qua.

        Returns
        -------
        dict
            Context cuối cùng, chứa các key nêu trên (key nào có tuỳ các bước đã chạy).

        Raises
        ------
        ValueError
            Thiếu ``definition`` khi ``metadata_only=True`` hoặc ``skip_ingestion=False``;
            hoặc thiếu cả ``rows_pages`` lẫn ``export_df`` khi ``skip_ingestion=False``.
        FileNotFoundError
            ``skip_ingestion=True`` nhưng không có rawdata.csv trong ``data_dir``;
            ``analysis_config=True`` nhưng không có ``analysis/analysis.json``; hoặc
            đường dẫn ``datatable_config`` không tồn tại.
        """
        cfg = self.config

        version      = cfg.version or datetime.now().strftime("%Y%m%d_%H%M%S")
        base_dir     = Path(cfg.output_dir)
        data_dir     = Path(cfg.data_dir) if cfg.data_dir else base_dir / "data"
        versioned_dir = base_dir / version   # datatable.xlsx goes here

        logger.info("Pipeline started  →  %s", versioned_dir)

        context: dict = {
            "definition":     cfg.definition,
            "rows_pages":     cfg.rows_pages,
            "export_df":      cfg.export_df,
            "data_dir":       str(data_dir),
            "output_dir":     str(versioned_dir),   # table step writes xlsx here
            "profile_status": cfg.profile_status,
            "skip_render":    cfg.skip_render,
            "table_indices":  cfg.table_indices,
            "version":        version,
            "lang":           cfg.lang,
        }

        # ── Metadata-only mode ────────────────────────────────────────────
        # Parse definition → save metadata.json immediately, skip rawdata.
        # Useful for building datatable artifacts before data_export.csv is ready.
        if cfg.metadata_only:
            if cfg.definition is None:
                raise ValueError("definition is required for metadata_only mode")
            from surveyflow.steps.ingestion.metadata_parser import parse_metadata
            from surveyflow.utils.io import save_json
            import json as _json
            data_dir.mkdir(parents=True, exist_ok=True)
            metadata      = parse_metadata(cfg.definition)
            metadata_path = data_dir / "metadata.json"
            save_json(metadata, metadata_path)
            logger.info("metadata_only: saved → %s", metadata_path)

            # If rawdata.csv already exists (survey re-run), annotate rawdata_columns
            # so the metadata remains fully functional for table/quality steps.
            rawdata_path = data_dir / "rawdata.csv"
            if rawdata_path.exists():
                from surveyflow.steps.ingestion.export_parser import annotate_rawdata_columns
                annotate_rawdata_columns(metadata_path, rawdata_path)
                metadata = _json.loads(metadata_path.read_text(encoding="utf-8"))
                logger.info("metadata_only: annotated rawdata_columns from existing rawdata")

            context["metadata"]      = metadata
            context["metadata_path"] = str(metadata_path)
            return context

        # ── Step 1: Ingestion ──────────────────────────────────────────────
        if not cfg.skip_ingestion:
            if cfg.definition is None:
                raise ValueError(
                    "definition is required when skip_ingestion=False"
                )
            if cfg.rows_pages is None and cfg.export_df is None:
                raise ValueError(
                    "rows_pages or export_df is required when skip_ingestion=False"
                )
            logger.info("── Step 1: Ingestion")
            context = IngestionStep().run(context)
        else:
            # Load existing rawdata + metadata from data_dir
            rawdata_path  = data_dir / "rawdata.csv"
            metadata_path = data_dir / "metadata.json"
            if not rawdata_path.exists():
                raise FileNotFoundError(
                    f"rawdata.csv not found in {data_dir}. "
                    "Run pipeline without skip_ingestion first."
                )
            logger.info("── Step 1: Ingestion (skipped — reading from %s)", data_dir)
            context["rawdata"]       = pd.read_csv(rawdata_path)
            with metadata_path.open(encoding="utf-8") as f:
                context["metadata"]  = json.load(f)
            context["rawdata_path"]  = str(rawdata_path)
            context["metadata_path"] = str(metadata_path)

        # ── Step 2: Quality check (optional, standalone) ──────────────────
        if cfg.run_quality:
            from surveyflow.steps.quality.quality_step import QualityStep
            logger.info("── Step 2: Quality check")
            context["base_output_dir"] = str(base_dir)
            context = QualityStep().run(context)

        # ── Derived variables / coded FT (in memory, before table & export) ──
        if cfg.datatable_config is not None or cfg.export_data or cfg.analysis_config:
            self._apply_derived(context, data_dir)

        # ── Advanced analysis (analysis/analysis.json → vX/analysis.xlsx) ──
        if cfg.analysis_config:
            from surveyflow.steps.analysis import ANALYSIS_FILE, load_analysis_config, run_analyses
            src = cfg.analysis_config
            if src is True:
                src = base_dir / "analysis" / ANALYSIS_FILE
                if not Path(src).exists():
                    raise FileNotFoundError(f"analysis config not found: {src}")
            analyses = load_analysis_config(src if isinstance(src, list) else str(src))
            if analyses:
                logger.info("── Analysis: %d analysis(es)", len(analyses))
                out = versioned_dir / "analysis.xlsx"
                context["analysis_results"] = run_analyses(
                    context["rawdata"], context["metadata"], analyses, out,
                    data_dir=data_dir, datasets=context.get("datasets"), lang=cfg.lang)
                context["analysis_path"] = str(out)

        # ── Data export (.sav + xlsx by code / by label) ──────────────────
        if cfg.export_data:
            from surveyflow.steps.export import export_data
            logger.info("── Export data → %s", versioned_dir)
            context["export_paths"] = export_data(
                context["rawdata"], context["metadata"], versioned_dir, lang=cfg.lang)

        # ── Step 3: Table (optional) ───────────────────────────────────────
        if cfg.datatable_config is not None:
            logger.info("── Step 3: Table — compute")
            context["df"]               = context["rawdata"]
            context["datatable_config"] = self._load_datatable_config(
                cfg.datatable_config
            )
            table_step = TableStep()
            context = table_step.compute(context)
            if not cfg.skip_render:
                logger.info("── Step 3: Table — render xlsx")
                context = table_step.render_xlsx(context)
                logger.info("── Step 3: Table — render chart_data")
                context = table_step.render_chart_data(context)

        # ── Step 4: Appendix (optional) ────────────────────────────────────
        if cfg.run_appendix:
            if "chart_data_path" not in context:
                logger.warning(
                    "AppendixStep skipped: chart_data_path not in context "
                    "(table step may have been skipped or had no output)."
                )
            else:
                from surveyflow.steps.appendix.appendix_step import AppendixStep
                logger.info("── Step 4: Appendix — generate slides.pptx")
                context = AppendixStep().run(context)

        logger.info("Pipeline complete.")
        return context

    # ── internal ──────────────────────────────────────────────────────────────

    def _apply_derived(self, context: dict, data_dir: Path) -> None:
        """Thêm biến derived (data/derived.json) và FT đã code vào rawdata + metadata trong context.

        Chỉ thay đổi trong bộ nhớ — rawdata.csv / metadata.json trên đĩa giữ nguyên.
        Được ``run()`` gọi trước bước analysis/export/table. Không làm gì nếu
        ``config.skip_derived=True``. Các bước: nạp ``data/ft_coded.csv`` thành câu
        MA ``"<Q>_OE"`` (``load_ft_coded``); nạp cấu hình derived từ
        ``config.derived_config`` (``None`` → ``{data_dir}/derived.json`` nếu có) và
        áp dụng bằng ``apply_derived``. Luôn ghi ``context["datasets"]`` (dict, có thể
        rỗng). Nếu dữ liệu có thay đổi: cập nhật ``context["rawdata"]`` +
        ``context["metadata"]``, và (khi không ``skip_render``) ghi 1 bản sao kèm cột
        derived ra ``data/rawdata_derived.csv`` để kiểm tra, lưu đường dẫn vào
        ``context["rawdata_derived_path"]`` (lỗi ghi file, VD file đang mở trong Excel,
        chỉ log warning, không dừng pipeline).

        Parameters
        ----------
        context : dict
            Context của pipeline; đọc ``rawdata``, ``metadata``; ghi ``datasets`` và có
            thể ghi ``rawdata``, ``metadata``, ``rawdata_derived_path``.
        data_dir : Path
            Thư mục data/ của survey (nơi chứa ft_coded.csv, derived.json, và nơi ghi
            rawdata_derived.csv).

        Returns
        -------
        None
            Cập nhật trực tiếp ``context``.
        """
        cfg = self.config
        if cfg.skip_derived:
            return
        from surveyflow.steps.derive import apply_derived, load_derived_config, load_ft_coded
        from surveyflow.steps.derive.derive import DERIVED_FILE

        # coded FT (data/ft_coded.csv) → MA questions "<Q>_OE"
        df0 = context["rawdata"]
        df, md = load_ft_coded(df0, context["metadata"], data_dir)
        changed = df is not df0

        source = cfg.derived_config
        if source is None:
            default = data_dir / DERIVED_FILE
            source = str(default) if default.exists() else None
        derived = load_derived_config(source)
        datasets: dict = {}
        if derived:
            logger.info("── Derived variables: %d definition(s)", len(derived))
            df, md = apply_derived(df, md, derived, datasets_out=datasets)
            changed = True
        context["datasets"] = datasets
        if not changed:
            return
        context["rawdata"] = df
        context["metadata"] = md
        if not cfg.skip_render:
            out = data_dir / "rawdata_derived.csv"
            try:
                df.to_csv(out, index=False, encoding="utf-8-sig")
                context["rawdata_derived_path"] = str(out)
            except OSError as e:      # e.g. file open in Excel — not fatal
                logger.warning("could not write %s: %s", out, e)

    @staticmethod
    def _load_datatable_config(source: str | dict | list) -> dict | list:
        """Nạp cấu hình datatable từ đường dẫn file, hoặc trả nguyên nếu đã là dict/list.

        Được ``run()`` gọi ở bước table với ``config.datatable_config``.

        Parameters
        ----------
        source : str | dict | list
            Đường dẫn tới datatable.json, hoặc nội dung đã parse (dict/list — trả lại
            nguyên văn, không copy).

        Returns
        -------
        dict | list
            Nội dung cấu hình datatable (thường là list các table item).

        Raises
        ------
        FileNotFoundError
            Khi ``source`` là đường dẫn nhưng file không tồn tại.
        """
        if isinstance(source, (dict, list)):
            return source
        path = Path(source)
        if not path.exists():
            raise FileNotFoundError(f"datatable_config not found: {path}")
        with path.open(encoding="utf-8") as f:
            return json.load(f)
