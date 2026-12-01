"""CLI entry point for surveyflow.

Installed as ``surveyflow-run`` after ``pip install surveyflow``.
Also callable directly via ``python run_pipeline.py`` in the project root.

Folder layout
-------------
output/SURVEY_NAME/
├── mcp/                ← definition.json + rows_page_*.json OR data_export.csv
├── data/               ← rawdata.csv + metadata.json (generated once from mcp/)
├── datatable/          ← datatable.json (managed by Claude)
├── v1/                 ← datatable.xlsx only
└── v2/

Usage — old mode (get_survey_rows)::

    surveyflow-run \\
        --mcp-dir    output/VN8947/mcp \\
        --output-dir output/VN8947     \\
        --version    v1

Usage — new mode (prepare_survey_data_file)::

    surveyflow-run \\
        --mcp-dir    output/VN8947/mcp              \\
        --export-csv output/VN8947/mcp/data_export.csv \\
        --output-dir output/VN8947                  \\
        --version    v1

Usage — table-only (data/ already exists)::

    surveyflow-run \\
        --output-dir output/VN8947 \\
        --version    v2

Usage — force re-ingestion::

    surveyflow-run \\
        --mcp-dir         output/VN8947/mcp \\
        --output-dir      output/VN8947     \\
        --version         v3                \\
        --force-ingestion

Usage — flat "Question"+"Data" xlsx input (alternative source format, see
surveyflow.steps.ingestion.flat_xlsx_import for the grouping heuristics)::

    surveyflow-run \\
        --xlsx-input      "VN9013 - Lighting product.xlsx" \\
        --mcp-dir         output/VN9013/mcp \\
        --output-dir      output/VN9013                    \\
        --version         v1
"""
from __future__ import annotations

import argparse
import json
import logging
import sys
from pathlib import Path

logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")


def _load_mcp_rows(mcp_dir: Path) -> tuple[dict, list[dict]]:
    """Old mode: load definition.json + rows_page_*.json from *mcp_dir*."""
    def_path = mcp_dir / "definition.json"
    if not def_path.exists():
        raise FileNotFoundError(f"definition.json not found in {mcp_dir}")

    with def_path.open(encoding="utf-8") as f:
        definition = json.load(f)
    with def_path.open("w", encoding="utf-8") as f:
        json.dump(definition, f, ensure_ascii=False, indent=2)

    rows_files = sorted(
        p for p in mcp_dir.glob("rows_page_*.json")
        if not p.stem.endswith("_text")
    )
    if not rows_files:
        raise FileNotFoundError(f"No rows_page_*.json found in {mcp_dir}")

    rows_pages = []
    for p in rows_files:
        with p.open(encoding="utf-8") as f:
            page = json.load(f)
        with p.open("w", encoding="utf-8") as f:
            json.dump(page, f, ensure_ascii=False, indent=2)
        rows_pages.append(page)

    logging.info("Loaded definition + %d row page(s) from %s", len(rows_pages), mcp_dir)
    return definition, rows_pages


def _load_mcp_export(mcp_dir: Path, export_csv: Path) -> tuple[dict, "pd.DataFrame"]:
    """New mode: load definition.json + parse data_export.csv."""
    from surveyflow.steps.ingestion.export_parser import parse_export_csv

    def_path = mcp_dir / "definition.json"
    if not def_path.exists():
        raise FileNotFoundError(f"definition.json not found in {mcp_dir}")
    if not export_csv.exists():
        raise FileNotFoundError(f"export CSV not found: {export_csv}")

    with def_path.open(encoding="utf-8") as f:
        definition = json.load(f)
    with def_path.open("w", encoding="utf-8") as f:
        json.dump(definition, f, ensure_ascii=False, indent=2)

    export_df = parse_export_csv(export_csv)
    logging.info("Loaded definition + export CSV (%d rows) from %s", len(export_df), mcp_dir)
    return definition, export_df


def main(argv: list[str] | None = None) -> None:
    from surveyflow import Pipeline, PipelineConfig

    parser = argparse.ArgumentParser(
        prog="surveyflow-run",
        description="SurveyFlow Pipeline Runner",
    )
    parser.add_argument(
        "--mcp-dir",
        default=None,
        help="Folder with definition.json (required for ingestion in both modes)",
    )
    parser.add_argument(
        "--export-csv",
        default=None,
        help="Path to data_export.csv (new mode: prepare_survey_data_file). "
             "If omitted, old mode (rows_page_*.json) is used.",
    )
    parser.add_argument(
        "--xlsx-input",
        default=None,
        help="Path to a flat 'Question'+'Data' 2-sheet .xlsx, or the QMe .zip "
             "export holding the same two tables as CSV (alternative "
             "source format — see surveyflow.steps.ingestion.flat_xlsx_import). "
             "Converts it into definition.json + data_export.csv under "
             "--mcp-dir, then proceeds like --export-csv mode. Any warnings "
             "from the heuristic converter are printed — always review them.",
    )
    parser.add_argument(
        "--output-dir",
        required=True,
        help="Base output folder (data/, datatable/, vX/ are created inside)",
    )
    parser.add_argument(
        "--data-dir",
        default=None,
        help="Folder for rawdata.csv + metadata.json (default: {output_dir}/data)",
    )
    parser.add_argument(
        "--version",
        default=None,
        help="Version tag for datatable.xlsx output, e.g. v1 (default: auto timestamp)",
    )
    parser.add_argument(
        "--datatable-config",
        default=None,
        help="Path to datatable.json (default: {output_dir}/datatable/datatable.json)",
    )
    parser.add_argument(
        "--force-ingestion",
        action="store_true",
        help="Re-run ingestion even if data/ already exists",
    )
    parser.add_argument(
        "--profile-status",
        default="approved",
        help="Comma-separated statuses e.g. approved,pending",
    )
    parser.add_argument(
        "--metadata-only",
        action="store_true",
        help="Parse definition.json → save metadata.json only. "
             "No data_export.csv needed. Use to quickly inspect questions "
             "before fetching rawdata.",
    )
    parser.add_argument(
        "--run-quality",
        action="store_true",
        help="Run quality check step (show_condition + contradiction validation). "
             "Writes quality/quality_report.json and quality/flagged_profiles.csv.",
    )
    parser.add_argument(
        "--lang",
        default="vi",
        help="Display language for table labels: 'vi' (default) or 'en'.",
    )
    parser.add_argument(
        "--appendix",
        action="store_true",
        help="Generate slides.pptx chart appendix after table step "
             "(requires python-pptx: pip install python-pptx).",
    )
    parser.add_argument(
        "--export-data",
        action="store_true",
        help="Write data.sav (needs pyreadstat: pip install surveyflow[spss]) + "
             "data_code.xlsx + data_label.xlsx to the version folder, "
             "including derived variables and coded FT.",
    )
    parser.add_argument(
        "--analysis",
        nargs="?",
        const=True,
        default=None,
        help="Run advanced analyses (penalty, psm, correlation, regression, kda, ca, "
             "kmeans) and write analysis.xlsx to the version folder. Optional path to "
             "the config; default <output-dir>/analysis/analysis.json.",
    )
    args = parser.parse_args(argv)

    output_dir = Path(args.output_dir)
    data_dir   = Path(args.data_dir) if args.data_dir else output_dir / "data"
    statuses   = [s.strip() for s in args.profile_status.split(",") if s.strip()]

    rawdata_exists = (data_dir / "rawdata.csv").exists()
    skip_ingestion = rawdata_exists and not args.force_ingestion

    # ── Load source files when ingestion is needed ─────────────────────────────
    definition, rows_pages, export_df = None, None, None

    needs_definition = not skip_ingestion or args.metadata_only

    if needs_definition:
        if not args.mcp_dir:
            parser.error(
                "--mcp-dir is required "
                + ("for --metadata-only" if args.metadata_only
                   else f"(data not found at {data_dir} or --force-ingestion was set)")
            )
        mcp_dir = Path(args.mcp_dir)

        if args.xlsx_input:
            from surveyflow.steps.ingestion.flat_xlsx_import import convert_xlsx_to_mcp
            result_x = convert_xlsx_to_mcp(Path(args.xlsx_input), mcp_dir)
            logging.info(
                "Converted %s -> %s + %s (%d warning(s))",
                args.xlsx_input, result_x["definition_path"],
                result_x["data_export_path"], len(result_x["warnings"]),
            )
            for w in result_x["warnings"]:
                logging.warning("  %s", w)
            args.export_csv = args.export_csv or result_x["data_export_path"]

        if args.metadata_only:
            # metadata-only: only need definition.json, no export CSV
            def_path = mcp_dir / "definition.json"
            if not def_path.exists():
                parser.error(f"definition.json not found in {mcp_dir}")
            import json as _json
            with def_path.open(encoding="utf-8") as _f:
                definition = _json.load(_f)
            logging.info("Loaded definition from %s", def_path)
        elif args.export_csv:
            # New mode: definition + data_export.csv
            definition, export_df = _load_mcp_export(mcp_dir, Path(args.export_csv))
        else:
            # Old mode: definition + rows_page_*.json
            definition, rows_pages = _load_mcp_rows(mcp_dir)

    # Resolve datatable config path
    datatable_config = args.datatable_config
    if datatable_config is None:
        default_dt = output_dir / "datatable" / "datatable.json"
        if default_dt.exists():
            datatable_config = str(default_dt)

    result = Pipeline(PipelineConfig(
        definition       = definition,
        rows_pages       = rows_pages,
        export_df        = export_df,
        output_dir       = str(output_dir),
        data_dir         = str(data_dir),
        skip_ingestion   = skip_ingestion,
        profile_status   = statuses,
        version          = args.version,
        datatable_config = datatable_config,
        run_quality      = args.run_quality,
        run_appendix     = args.appendix,
        export_data      = args.export_data,
        analysis_config  = args.analysis,
        lang             = args.lang,
        metadata_only    = args.metadata_only,
    )).run()

    print("\n--- Output ---")
    if args.metadata_only:
        print(f"  metadata : {result['metadata_path']}  (definition-only, no rawdata)")
        return
    print(f"  rawdata  : {result['rawdata_path']}")
    print(f"  metadata : {result['metadata_path']}")
    for _k, _p in (result.get("export_paths") or {}).items():
        print(f"  export   : {_p}")
    if "analysis_path" in result:
        print(f"  analysis : {result['analysis_path']}")
    if "quality_report_path" in result:
        rpt = result["quality_report"]
        s   = rpt.get("summary", {})
        print(f"  quality  : {result['quality_report_path']}")
        print(f"             flagged={s.get('flagged_count',0)}  "
              f"missing={s.get('missing',0)}  "
              f"routed_missing={s.get('routed_missing',0)}  "
              f"extraneous={s.get('extraneous',0)}  "
              f"contradiction={s.get('contradiction',0)}")
    if "datatable_path" in result:
        print(f"  datatable: {result['datatable_path']}")
    if "slides_path" in result:
        print(f"  slides   : {result['slides_path']}")
    print(f"  rows     : {result['rawdata'].shape[0]}")
    print(f"  version  : {result['version']}")


if __name__ == "__main__":
    main()
