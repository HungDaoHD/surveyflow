"""FetchStep — lấy survey definition + dữ liệu trả lời từ 1 QMe MCP client và lưu vào mcp/.

Step này không nằm trong ``Pipeline.run`` mặc định; gọi tay ``FetchStep().run(context)``
trước khi chạy pipeline (output của nó là input cho IngestionStep).

Hai chế độ (mode)
-----------------
``rows``   (mặc định)
    Gọi ``get_survey_definition`` rồi lật trang qua ``get_survey_rows``
    (offset += số dòng nhận được cho tới khi ``has_more`` là false).
    Lưu:
      - ``<mcp_dir>/definition.json``
      - ``<mcp_dir>/rows_page_1.json``, ``rows_page_2.json``, …

``export``
    Gọi ``get_survey_definition`` rồi kích hoạt job export toàn bộ qua
    ``prepare_survey_data_file``, poll cho tới khi ready, và đọc CSV theo từng
    chunk qua ``read_survey_data_file``.
    Lưu:
      - ``<mcp_dir>/definition.json``
      - ``<mcp_dir>/data_export.csv``

Client interface (duck-typed)
-----------------------------
Object ``client`` truyền qua context phải có các method:

    client.get_survey_definition(survey_id)
    client.get_survey_rows(survey_id, date_from, date_to,
                           offset, limit, format, profile_status)
    client.prepare_survey_data_file(survey_id, format, force_refresh)
    client.get_survey_data_file_status(job_id)
    client.read_survey_data_file(job_id, file, offset, limit)

Nếu client có thêm ``fetch_rows`` / ``export_csv`` (như ``QMeClient``) thì toàn bộ luồng
chạy trong 1 MCP session duy nhất; không có thì gọi từng method ở trên (mỗi lần 1 session).

Context inputs (key đọc)
------------------------
client          : object  MCP client duck-typed (bắt buộc)
survey_id       : int     QMe survey ID (bắt buộc)
mcp_dir         : str     thư mục đích để lưu file (bắt buộc)
mode            : str     "rows" (mặc định) hoặc "export"
date_from       : str     YYYY-MM-DD, mặc định "2020-01-01"  (rows mode)
date_to         : str     YYYY-MM-DD, mặc định "2030-12-31"  (rows mode)
rows_limit      : int     số dòng mỗi trang ở rows mode, mặc định 200, tối đa 200
profile_status  : list    VD ["approved"], mặc định ["approved"] (rows mode)
force_refresh   : bool    có ép tạo job export mới không (export mode), mặc định False
chunk_limit     : int     số dòng mỗi chunk ở export mode, mặc định 500

Context outputs (rows mode)
---------------------------
mcp_dir         : str     đường dẫn thư mục đã lưu file
definition      : dict    definition.json đã parse
rows_pages      : list    list các dict rows_page_*.json đã parse

Context outputs (export mode)
------------------------------
mcp_dir         : str     đường dẫn thư mục đã lưu file
definition      : dict    definition.json đã parse
export_csv      : str     đường dẫn data_export.csv đã lưu
"""

from __future__ import annotations

import csv as csv_mod
import io
import json
import logging
import time
from pathlib import Path
from typing import Any

from surveyflow.core.base import Step

logger = logging.getLogger(__name__)


class FetchStep(Step):
    """Step tải definition + data của 1 survey từ QMe MCP và lưu vào ``mcp_dir``.

    Xem module docstring để biết đầy đủ các key context đọc/ghi và 2 chế độ
    ``rows`` / ``export``. Thường dùng: dựng ``QMeClient`` → gọi
    ``FetchStep().run({"client": ..., "survey_id": ..., "mcp_dir": ..., "mode": "export"})``
    → dùng ``definition`` + ``export_csv`` cho ``PipelineConfig``.
    """

    def run(self, context: dict[str, Any]) -> dict[str, Any]:
        """Chạy fetch theo ``context["mode"]`` (``"export"`` hoặc mặc định ``"rows"``).

        Parameters
        ----------
        context : dict[str, Any]
            Context chứa các key input (xem module docstring). ``mode == "export"`` →
            ``_fetch_export``; giá trị khác → ``_fetch_rows``.

        Returns
        -------
        dict[str, Any]
            Context đã ghi ``mcp_dir``, ``definition`` và ``rows_pages`` (rows mode)
            hoặc ``export_csv`` (export mode).

        Raises
        ------
        KeyError
            Thiếu ``client``, ``survey_id`` hoặc ``mcp_dir`` trong context.
        RuntimeError
            Lỗi job export (xem ``_fetch_export``).
        """
        mode = context.get("mode", "rows")
        if mode == "export":
            return self._fetch_export(context)
        return self._fetch_rows(context)

    # ── rows mode ─────────────────────────────────────────────────────────────

    def _fetch_rows(self, context: dict[str, Any]) -> dict[str, Any]:
        """Rows mode: lấy definition + mọi trang ``get_survey_rows`` và lưu ra file JSON.

        Được ``run()`` gọi khi mode khác ``"export"``. Nếu client có ``fetch_rows``
        (``QMeClient``) → lấy hết trong 1 session; ngược lại (client duck-typed, VD
        trong test) gọi ``get_survey_definition`` rồi lặp ``get_survey_rows``
        (``format="code"``) tối đa 500 trang, dừng khi ``has_more`` false hoặc trang
        trả 0 dòng. Ghi ``definition.json`` và ``rows_page_{n}.json`` vào ``mcp_dir``
        (tạo thư mục nếu chưa có).

        Parameters
        ----------
        context : dict[str, Any]
            Đọc ``client``, ``survey_id``, ``mcp_dir``, ``date_from`` (mặc định
            ``"2020-01-01"``), ``date_to`` (mặc định ``"2030-12-31"``), ``rows_limit``
            (mặc định 200), ``profile_status`` (mặc định ``["approved"]``).

        Returns
        -------
        dict[str, Any]
            Context đã ghi ``mcp_dir`` (str), ``definition`` (dict), ``rows_pages``
            (list[dict]).
        """
        client         = context["client"]
        survey_id      = context["survey_id"]
        mcp_dir        = Path(context["mcp_dir"])
        date_from      = context.get("date_from", "2020-01-01")
        date_to        = context.get("date_to",   "2030-12-31")
        limit          = int(context.get("rows_limit", 200))
        profile_status = context.get("profile_status", ["approved"])

        mcp_dir.mkdir(parents=True, exist_ok=True)

        # Single-session path: definition + all row pages in one MCP session.
        # Falls back to per-call path for duck-typed test clients.
        if hasattr(client, "fetch_rows"):
            logger.info("[fetch-rows] Single-session fetch (definition + all pages) …")
            definition, rows_pages = client.fetch_rows(
                survey_id,
                date_from=date_from,
                date_to=date_to,
                limit=limit,
                profile_status=profile_status,
            )
            (mcp_dir / "definition.json").write_text(
                json.dumps(definition, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            logger.info("  → definition.json saved")
            for idx, rows_data in enumerate(rows_pages, start=1):
                page_path = mcp_dir / f"rows_page_{idx}.json"
                page_path.write_text(
                    json.dumps(rows_data, ensure_ascii=False, indent=2), encoding="utf-8"
                )
                logger.info("  → rows_page_%d.json saved (%d rows)",
                            idx, len(rows_data.get("rows", [])))
            logger.info("  Done → %s (%d pages)", mcp_dir, len(rows_pages))
        else:
            # Legacy: one MCP session per call (N+1 session.initialize() calls).
            logger.info("[fetch-rows] Fetching definition …")
            definition = client.get_survey_definition(survey_id)
            (mcp_dir / "definition.json").write_text(
                json.dumps(definition, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            logger.info("  → definition.json saved")

            logger.info("[fetch-rows] Fetching rows …")
            page, offset = 1, 0
            rows_pages: list[dict] = []
            MAX_PAGES = 500
            while page <= MAX_PAGES:
                rows_data = client.get_survey_rows(
                    survey_id,
                    date_from=date_from,
                    date_to=date_to,
                    offset=offset,
                    limit=limit,
                    format="code",
                    profile_status=profile_status,
                )
                (mcp_dir / f"rows_page_{page}.json").write_text(
                    json.dumps(rows_data, ensure_ascii=False, indent=2), encoding="utf-8"
                )
                rows_pages.append(rows_data)
                count = len(rows_data.get("rows", []))
                logger.info("  → page %d: %d rows", page, count)
                if not rows_data.get("pagination", {}).get("has_more"):
                    break
                if count == 0:
                    logger.warning("[fetch-rows] has_more=True but 0 rows — stopping")
                    break
                offset += count
                page   += 1
            else:
                logger.warning("[fetch-rows] Reached MAX_PAGES=%d — stopped early", MAX_PAGES)
            logger.info("  Done → %s (%d pages)", mcp_dir, page)

        context["mcp_dir"]    = str(mcp_dir)
        context["definition"] = definition
        context["rows_pages"] = rows_pages
        return context

    # ── export mode ───────────────────────────────────────────────────────────

    def _fetch_export(self, context: dict[str, Any]) -> dict[str, Any]:
        """Export mode: lấy definition + toàn bộ data CSV qua job export, lưu data_export.csv.

        Được ``run()`` gọi khi ``mode == "export"``. Ghi ``definition.json``; sau đó
        nếu client có ``export_csv`` (``QMeClient``) → prepare + poll + read trong 1
        session; ngược lại gọi ``prepare_survey_data_file`` (``format="code"``), poll
        ``get_survey_data_file_status`` tối đa 120 lần (mỗi lần chờ
        ``retry_after_seconds``, mặc định 5, tối đa 60 giây) rồi đọc chunk bằng
        ``_read_all_chunks``. CSV được ghi với encoding ``utf-8-sig`` (BOM để Excel mở
        đúng UTF-8).

        Parameters
        ----------
        context : dict[str, Any]
            Đọc ``client``, ``survey_id``, ``mcp_dir``, ``force_refresh`` (mặc định
            ``False``), ``chunk_limit`` (mặc định 500).

        Returns
        -------
        dict[str, Any]
            Context đã ghi ``mcp_dir`` (str), ``definition`` (dict), ``export_csv``
            (str, đường dẫn data_export.csv).

        Raises
        ------
        RuntimeError
            ``prepare_survey_data_file`` không trả ``job_id``; job có status
            ``"error"``; hoặc job chưa ready sau 120 lần poll.
        """
        client        = context["client"]
        survey_id     = context["survey_id"]
        mcp_dir       = Path(context["mcp_dir"])
        force_refresh = context.get("force_refresh", False)
        chunk_limit   = int(context.get("chunk_limit", 500))

        mcp_dir.mkdir(parents=True, exist_ok=True)

        # 1. Definition
        logger.info("[fetch-export] Fetching definition …")
        definition = client.get_survey_definition(survey_id)
        (mcp_dir / "definition.json").write_text(
            json.dumps(definition, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        logger.info("  → definition.json saved")

        # 2-4. Trigger export, poll, read all chunks
        # If the client supports single-session export (QMeClient.export_csv),
        # run the entire prepare→poll→read flow in one MCP session to avoid
        # the session.initialize() overhead on every individual call.
        # Fall back to the legacy per-call path for duck-typed test clients.
        if hasattr(client, "export_csv"):
            logger.info("[fetch-export] Running prepare+poll+read in single session …")
            data_csv = client.export_csv(
                survey_id,
                force_refresh=force_refresh,
                chunk_limit=chunk_limit,
            )
        else:
            logger.info("[fetch-export] Triggering data export (format=code) …")
            prep   = client.prepare_survey_data_file(survey_id, format="code",
                                                      force_refresh=force_refresh)
            job_id = prep.get("job_id")
            if not job_id:
                logger.debug("[fetch-export] prepare_survey_data_file response: %s", prep)
                raise RuntimeError(
                    "[fetch-export] prepare_survey_data_file returned no job_id"
                )
            logger.info("  job_id=%s  status=%s", job_id, prep.get("status"))

            logger.info("[fetch-export] Waiting for export job to be ready …")
            MAX_POLL  = 120
            MAX_SLEEP = 60
            for _poll in range(MAX_POLL):
                status_resp = client.get_survey_data_file_status(job_id)
                status      = status_resp.get("status", "")
                logger.info("  status=%s", status)
                if status == "ready":
                    break
                if status == "error":
                    logger.debug("[fetch-export] job status response: %s", status_resp)
                    raise RuntimeError("[fetch-export] Export job failed")
                wait = min(int(status_resp.get("retry_after_seconds", 5)), MAX_SLEEP)
                time.sleep(wait)
            else:
                raise RuntimeError(
                    f"[fetch-export] Export job did not complete after {MAX_POLL} polls"
                )

            logger.info("[fetch-export] Reading data CSV …")
            data_csv = self._read_all_chunks(client, job_id, "data", chunk_limit)

        # Write with BOM so Excel/Windows opens as UTF-8 without font errors
        export_path = mcp_dir / "data_export.csv"
        export_path.write_text(data_csv, encoding="utf-8-sig")
        row_count = max(0, data_csv.count("\n") - 1)
        logger.info("  → data_export.csv saved  (~%d data rows)", row_count)

        logger.info("  Done → %s", mcp_dir)

        context["mcp_dir"]    = str(mcp_dir)
        context["definition"] = definition
        context["export_csv"] = str(export_path)
        return context

    # ── chunk reader (shared) ─────────────────────────────────────────────────

    @staticmethod
    def _read_all_chunks(client: Any, job_id: int,
                         file_type: str, limit: int) -> str:
        """Đọc tất cả chunk của *file_type* qua ``read_survey_data_file``, trả về chuỗi CSV đã ghép.

        Được ``_fetch_export`` gọi ở đường legacy (client không có ``export_csv``).
        Lặp tối đa 2000 chunk; dừng khi ``pagination.has_more`` false hoặc
        ``rows_remaining`` == 0 (chỉ khi response có key ``rows_remaining``), offset
        kế tiếp lấy từ ``pagination.next_offset`` (mặc định ``offset + limit``).

        Xử lý các dạng dữ liệu MCP tool có thể trả về:
          - str thuần           → text CSV thô (coi như đã đủ, dừng luôn)
          - dict.csv / .content → field chứa text CSV
          - dict.rows (str[])   → list các dòng CSV dạng chuỗi
          - dict.rows (list[])  → list mảng / dict mỗi dòng → render bằng module csv
            (dict: chỉ ghi header ở chunk offset 0)
          - dạng khác           → log warning và dừng

        Parameters
        ----------
        client : Any
            MCP client duck-typed có method ``read_survey_data_file``.
        job_id : int
            ID job export trả về từ ``prepare_survey_data_file``.
        file_type : str
            File cần đọc: ``"data"`` hoặc ``"definition"``.
        limit : int
            Số dòng mỗi chunk.

        Returns
        -------
        str
            Toàn bộ nội dung CSV đã ghép.
        """
        MAX_CHUNKS = 2000
        parts: list[str] = []
        offset    = 0
        chunk_num = 0

        while chunk_num < MAX_CHUNKS:
            chunk_num += 1
            chunk = client.read_survey_data_file(
                job_id, file=file_type, offset=offset, limit=limit
            )

            if isinstance(chunk, str):
                parts.append(chunk)
                break  # plain text — no pagination info, assume complete

            if isinstance(chunk, dict):
                csv_text = chunk.get("csv") or chunk.get("content") or ""
                rows_val = chunk.get("rows", [])

                if csv_text:
                    # Ensure trailing newline for clean concatenation
                    parts.append(csv_text if csv_text.endswith("\n") else csv_text + "\n")

                elif rows_val:
                    if isinstance(rows_val[0], str):
                        # List of pre-formatted CSV row strings
                        parts.append("\n".join(rows_val) + "\n")
                    elif isinstance(rows_val[0], (list, dict)):
                        buf = io.StringIO()
                        if isinstance(rows_val[0], dict):
                            writer = csv_mod.DictWriter(buf, fieldnames=list(rows_val[0].keys()))
                            if offset == 0:
                                writer.writeheader()
                            writer.writerows(rows_val)
                        else:
                            writer = csv_mod.writer(buf)
                            writer.writerows(rows_val)
                        parts.append(buf.getvalue())

                pagination      = chunk.get("pagination", {})
                rows_remaining  = pagination.get("rows_remaining", 0)
                has_more        = pagination.get("has_more", False)
                next_offset     = pagination.get("next_offset", offset + limit)

                logger.info(
                    "  [%s] chunk %d: offset=%d  remaining=%d",
                    file_type, chunk_num, offset, rows_remaining,
                )

                if not has_more or ("rows_remaining" in pagination and rows_remaining == 0):
                    break
                offset = next_offset

            else:
                # Unknown shape — stop
                logger.warning(
                    "[fetch-export] Unexpected chunk type %s at offset=%d — stopping.",
                    type(chunk).__name__, offset,
                )
                break

        else:
            logger.warning(
                "[fetch-export] Reached MAX_CHUNKS=%d for file_type=%s — stopped early",
                MAX_CHUNKS, file_type,
            )

        return "".join(parts)
