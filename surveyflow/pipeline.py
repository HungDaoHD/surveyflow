"""SurveyFlow Pipeline — orchestrates Ingestion → Table."""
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
    """Run the full survey data pipeline.

    Folder layout
    -------------
    output_dir/
    ├── data/           ← rawdata.csv + metadata.json (generated once from mcp/)
    ├── datatable/      ← datatable.json (managed by Claude)
    ├── v1/             ← datatable.xlsx only
    └── v2/

    Usage — first run (ingestion + table)
    -------------------------------------
    >>> pipeline = Pipeline(PipelineConfig(
    ...     definition       = definition,
    ...     rows_pages       = rows_pages,
    ...     output_dir       = "output/VN8947",
    ...     datatable_config = "output/VN8947/datatable/datatable.json",
    ...     version          = "v1",
    ... ))
    >>> result = pipeline.run()

    Usage — table-only (data already exists)
    -----------------------------------------
    >>> pipeline = Pipeline(PipelineConfig(
    ...     output_dir       = "output/VN8947",
    ...     skip_ingestion   = True,
    ...     datatable_config = "output/VN8947/datatable/datatable.json",
    ...     version          = "v2",
    ... ))
    >>> result = pipeline.run()
    """

    def __init__(self, config: PipelineConfig) -> None:
        self.config = config

    # ── public ────────────────────────────────────────────────────────────────

    def run(self) -> dict:
        """Execute pipeline steps and return the final context dict."""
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
        """Add derived variables (data/derived.json) to context rawdata +
        metadata in memory; rawdata.csv / metadata.json stay untouched. A copy
        with the derived columns is written to data/rawdata_derived.csv for
        inspection."""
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
        if isinstance(source, (dict, list)):
            return source
        path = Path(source)
        if not path.exists():
            raise FileNotFoundError(f"datatable_config not found: {path}")
        with path.open(encoding="utf-8") as f:
            return json.load(f)
