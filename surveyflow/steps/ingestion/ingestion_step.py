"""Bước ingestion: definition + dữ liệu trả lời → rawdata.csv + metadata.json.

Module định nghĩa ``IngestionStep`` — bước đầu tiên của Pipeline. Hỗ trợ 2 đường input:

* **Export mode** (đường chuẩn hiện nay): ``definition.json`` (get_survey_definition)
  + ``export_df`` (DataFrame đã parse từ ``data_export.csv`` bằng
  ``export_parser.parse_export_csv``).
* **Row-pages mode** (đường cũ): ``definition`` + danh sách ``rows_pages`` (các trang
  trả về từ get_survey_rows).

Cả 2 đường đều ghi ``rawdata.csv`` + ``metadata.json`` vào ``data_dir`` và đưa kết quả
vào ``context`` cho các bước sau (table step...).
"""

from __future__ import annotations

import json
import logging
from pathlib import Path
from typing import Any

import pandas as pd

from surveyflow.core.base import Step
from surveyflow.steps.ingestion.data_parser import (
    encode_records,
    parse_rows,
    records_to_dataframe,
)
from surveyflow.steps.ingestion.metadata_parser import parse_metadata
from surveyflow.utils.io import save_csv, save_json

logger = logging.getLogger(__name__)


class IngestionStep(Step):
    """Step ingestion: chuyển definition + dữ liệu QMe thành rawdata.csv + metadata.json.

    Được ``Pipeline`` gọi đầu tiên (trừ khi ``skip_ingestion=True``). Tự chọn đường xử lý:
    có ``context["export_df"]`` → export mode (``_run_export``), không có → row-pages
    mode (``_run_rows``).

    Flow (row-pages mode)
    ---------------------
    1. parse_metadata(definition)        → metadata keyed theo str(question_id)
    2. parse_rows(pages, definition)     → các record thô dạng text/code
    3. encode_records(records, metadata) → SA → int, NUM → số, phần còn lại giữ nguyên
    4. records_to_dataframe(records)     → DataFrame có thứ tự cột chuẩn
    5. lưu rawdata.csv + metadata.json

    Flow (export mode)
    ------------------
    parse_metadata → patch_metadata → convert_export_to_rawdata → lọc profile_status
    → recode_area_questions → lưu rawdata.csv → annotate_rawdata_columns
    → rename_matrix_columns.

    Context inputs (key được đọc)
    -----------------------------
    definition     : dict   response thô của get_survey_definition (bắt buộc)
    export_df      : pd.DataFrame | None   export đã parse (export mode)
    rows_pages     : list   các response thô của get_survey_rows, mỗi trang 1 phần tử
                            (bắt buộc ở row-pages mode)
    data_dir       : str    thư mục đích cho rawdata.csv + metadata.json
    output_dir     : str    fallback khi không có ``data_dir`` (mặc định ``"."``)
    profile_status : list[str]  các trạng thái profile được giữ lại, mặc định
                            ``["approved", "pending"]``; rỗng/None → giữ tất cả

    Context outputs (key được ghi)
    ------------------------------
    rawdata        : pd.DataFrame   đọc lại từ rawdata.csv vừa ghi
    metadata       : dict
    rawdata_path   : str
    metadata_path  : str
    """

    def run(self, context: dict[str, Any]) -> dict[str, Any]:
        """Chạy bước ingestion, chọn export mode hoặc row-pages mode theo context.

        Được ``Pipeline.run()`` gọi. Nếu ``context["export_df"]`` khác None → gọi
        ``_run_export``, ngược lại gọi ``_run_rows``.

        Parameters
        ----------
        context : dict[str, Any]
            Context dùng chung của Pipeline (xem docstring của class để biết các key
            được đọc/ghi).

        Returns
        -------
        dict[str, Any]
            Chính ``context`` đã được bổ sung ``rawdata``, ``metadata``,
            ``rawdata_path``, ``metadata_path``.
        """
        if context.get("export_df") is not None:
            return self._run_export(context)
        return self._run_rows(context)

    def _run_export(self, context: dict[str, Any]) -> dict[str, Any]:
        """Ingestion theo định dạng export: definition + export_df → rawdata.csv + metadata.json.

        Gọi từ ``run()`` khi context có ``export_df``. Các bước: ``parse_metadata`` và lưu
        metadata.json → ``patch_metadata`` → ``convert_export_to_rawdata`` → lọc theo
        ``profile_status`` (nếu rawdata có cột ``profile_status``, so sánh không phân biệt
        hoa/thường) → ``recode_area_questions`` → lưu rawdata.csv →
        ``annotate_rawdata_columns`` → ``rename_matrix_columns`` → đọc lại metadata.json.

        Parameters
        ----------
        context : dict[str, Any]
            Context Pipeline. Đọc ``definition``, ``export_df`` (phải là pd.DataFrame),
            ``data_dir`` (hoặc ``output_dir``, mặc định ``"."``), ``profile_status``
            (mặc định ``["approved", "pending"]``).

        Returns
        -------
        dict[str, Any]
            ``context`` đã ghi thêm ``rawdata``, ``metadata``, ``rawdata_path``,
            ``metadata_path``.

        Raises
        ------
        TypeError
            Khi ``export_df`` không phải pd.DataFrame (VD truyền đường dẫn file thay vì
            kết quả của ``parse_export_csv()``).
        KeyError
            Khi thiếu ``definition`` hoặc ``export_df`` trong context.
        """
        from surveyflow.steps.ingestion.export_parser import (
            annotate_rawdata_columns,
            convert_export_to_rawdata,
            patch_metadata,
            recode_area_questions,
            rename_matrix_columns,
        )

        import pandas as _pd

        definition = context["definition"]
        export_df  = context["export_df"]
        
        if not isinstance(export_df, _pd.DataFrame):
            raise TypeError(
                f"export_df must be a pd.DataFrame, got {type(export_df).__name__}. "
                "Use parse_export_csv() to parse data_export.csv first."
            )
        output_dir = Path(context.get("data_dir") or context.get("output_dir", "."))
        output_dir.mkdir(parents=True, exist_ok=True)

        rawdata_path  = output_dir / "rawdata.csv"
        metadata_path = output_dir / "metadata.json"

        logger.info("Parsing metadata (export mode) …")
        metadata = parse_metadata(definition)
        save_json(metadata, metadata_path)

        metadata = patch_metadata(metadata_path, metadata)

        logger.info("Converting export to rawdata …")
        df = convert_export_to_rawdata(export_df, output_dir)

        # Apply profile_status filter (mirrors old-mode parse_rows behaviour)
        profile_status = context.get("profile_status", ["approved", "pending"])
        if profile_status and "profile_status" in df.columns:
            allowed = {s.lower() for s in profile_status}
            before  = len(df)
            df      = df[df["profile_status"].str.lower().isin(allowed)].reset_index(drop=True)
            logger.info(
                "profile_status filter %s: %d → %d rows", allowed, before, len(df)
            )

        recode_area_questions(df, metadata, metadata_path)
        metadata = json.loads(metadata_path.read_text(encoding="utf-8"))

        save_csv(df, rawdata_path)
        logger.info("Saved → %s", rawdata_path)

        annotate_rawdata_columns(metadata_path, rawdata_path)
        rename_matrix_columns(metadata_path, rawdata_path)
        metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
        logger.info("Saved → %s", metadata_path)

        context["rawdata"]       = pd.read_csv(rawdata_path)
        context["metadata"]      = metadata
        context["rawdata_path"]  = str(rawdata_path)
        context["metadata_path"] = str(metadata_path)
        return context

    def _run_rows(self, context: dict[str, Any]) -> dict[str, Any]:
        """Ingestion theo row pages: definition + rows_pages → rawdata.csv + metadata.json.

        Gọi từ ``run()`` khi context không có ``export_df``. Các bước: ``parse_metadata``
        → dựng map ``{question_id: other_choice_codes}`` để đặt tên cột other_text →
        ``parse_rows`` (lọc theo ``profile_status``) → ``encode_records`` →
        ``records_to_dataframe`` → lưu rawdata.csv + metadata.json.

        Parameters
        ----------
        context : dict[str, Any]
            Context Pipeline. Đọc ``definition``, ``rows_pages``, ``data_dir`` (hoặc
            ``output_dir``, mặc định ``"."``), ``profile_status`` (mặc định
            ``["approved", "pending"]``; rỗng → không lọc).

        Returns
        -------
        dict[str, Any]
            ``context`` đã ghi thêm ``rawdata``, ``metadata``, ``rawdata_path``,
            ``metadata_path``.

        Raises
        ------
        KeyError
            Khi thiếu ``definition`` hoặc ``rows_pages`` trong context.
        """
        definition = context["definition"]
        rows_pages = context["rows_pages"]
        output_dir = Path(context.get("data_dir") or context.get("output_dir", "."))
        output_dir.mkdir(parents=True, exist_ok=True)

        # 1. metadata
        logger.info("Parsing metadata …")
        metadata = parse_metadata(definition)

        # 2. raw records (API returns numeric codes directly)
        profile_status = context.get("profile_status", ["approved", "pending"])
        logger.info(
            "Parsing %d row page(s) [filter: %s] …",
            len(rows_pages),
            profile_status or "all",
        )
        # Build {question_id: [other_choice_codes]} for other_text column naming
        other_codes_map: dict[int, list[str]] = {
            meta["question_id"]: meta["other_choice_codes"]
            for meta in metadata["questions"].values()
            if meta.get("other_choice_codes")
        }
        raw_records = parse_rows(
            rows_pages, definition, profile_status,
            other_codes_map or None,
        )
        logger.info("  → %d respondent rows", len(raw_records))

        # 3. encode answers to numeric codes
        encoded_records = encode_records(raw_records, metadata)

        # 4. DataFrame
        df = records_to_dataframe(encoded_records, definition, metadata)

        # 6. save
        rawdata_path  = output_dir / "rawdata.csv"
        metadata_path = output_dir / "metadata.json"
        save_csv(df, rawdata_path)
        save_json(metadata, metadata_path)

        logger.info("Saved → %s", rawdata_path)
        logger.info("Saved → %s", metadata_path)

        context["rawdata"]       = pd.read_csv(rawdata_path)
        context["metadata"]      = metadata
        context["rawdata_path"]  = str(rawdata_path)
        context["metadata_path"] = str(metadata_path)
        return context
        