"""QMe MCP client — lớp bọc mỏng (async) quanh MCP SDK (transport streamable HTTP).

Dùng để gọi các tool MCP của QMe (definition, rows, export CSV) từ Python, thường
được truyền vào ``FetchStep`` qua ``context["client"]``.

Usage (cách dùng)
-----------------
    from surveyflow.steps.fetch.client import QMeClient

    client = QMeClient(url, access_token)
    definition = client.get_survey_definition(survey_id)

Client **không giữ trạng thái xác thực** — chỉ nhận 1 bearer token khi khởi tạo và
không bao giờ tự refresh. Việc lấy/refresh token thuộc về ứng dụng gọi (VD
``main.py`` hoặc APDP).

Duck-type compatibility (tương thích duck-typing)
-------------------------------------------------
``QMeClient`` thoả interface mà ``FetchStep`` yêu cầu:

    client.get_survey_definition(survey_id)
    client.get_survey_rows(survey_id, date_from, date_to,
                           offset, limit, format, profile_status)
    client.prepare_survey_data_file(survey_id, format, force_refresh)
    client.get_survey_data_file_status(job_id)
    client.read_survey_data_file(job_id, file, offset, limit)
"""

from __future__ import annotations

import asyncio
import json
from typing import Any


class QMeClient:
    """QMe MCP client dùng MCP SDK chính thức (transport streamable HTTP).

    Mỗi method public tự mở 1 kết nối + 1 ``ClientSession`` riêng (qua
    ``asyncio.run``). Các method ``fetch_export`` / ``fetch_rows`` / ``export_csv``
    gộp nhiều lời gọi tool vào **1** session để giảm overhead ``initialize()``.
    Cần package ``mcp`` (import lúc gọi).

    Parameters
    ----------
    url : str
        Base URL của endpoint QMe MCP, VD ``"https://retail.qand.me/api/mcp"``.
    access_token : str
        Bearer token cho session hiện tại. Phía gọi chịu trách nhiệm cung cấp token
        hợp lệ và xử lý hết hạn / đăng nhập lại.
    """

    def __init__(self, url: str, access_token: str) -> None:
        """Lưu URL endpoint và bearer token (không kết nối ngay).

        Parameters
        ----------
        url : str
            Base URL của endpoint QMe MCP (lưu vào ``self.url``).
        access_token : str
            Bearer token (lưu vào ``self.token``, gửi trong header ``Authorization``).
        """
        self.url   = url
        self.token = access_token

    # ── low-level transport ───────────────────────────────────────────────────

    def _call(self, tool_name: str, arguments: dict) -> Any:
        """Gọi đồng bộ 1 tool MCP (mỗi lần gọi mở 1 session mới) và trả kết quả đã parse.

        Được các method ``get_survey_*`` / ``prepare_survey_data_file`` /
        ``read_survey_data_file`` dùng. Không gọi được khi đang ở trong 1 event loop
        đang chạy (dùng ``asyncio.run``).

        Parameters
        ----------
        tool_name : str
            Tên tool MCP, VD ``"get_survey_definition"``.
        arguments : dict
            Tham số truyền cho tool.

        Returns
        -------
        Any
            Kết quả của ``_call_async``.
        """
        return asyncio.run(self._call_async(tool_name, arguments))

    async def _call_async(self, tool_name: str, arguments: dict) -> Any:
        """Bản async của ``_call``: mở kết nối + session, ``initialize()``, gọi tool, parse kết quả.

        Parameters
        ----------
        tool_name : str
            Tên tool MCP.
        arguments : dict
            Tham số truyền cho tool.

        Returns
        -------
        Any
            Nếu phần content đầu tiên có ``text``: JSON đã parse (dict/list), hoặc chính
            chuỗi text nếu không parse được JSON. Không có text → trả nguyên object
            result của MCP SDK.
        """
        from mcp import ClientSession
        from mcp.client.streamable_http import streamablehttp_client

        headers = {"Authorization": f"Bearer {self.token}"}
        async with streamablehttp_client(self.url, headers=headers) as (r, w, _):
            async with ClientSession(r, w) as session:
                await session.initialize()
                result = await session.call_tool(tool_name, arguments)

        if result.content and hasattr(result.content[0], "text"):
            try:
                return json.loads(result.content[0].text)
            except Exception:
                return result.content[0].text
        return result

    @staticmethod
    async def _tool(session: Any, tool_name: str, arguments: dict) -> Any:
        """Gọi *tool_name* trên 1 *session* đã ``initialize()`` sẵn và parse kết quả.

        Dùng bên trong các luồng 1-session (``_fetch_export_async``,
        ``_fetch_rows_async``, ``_export_csv_async``).

        Parameters
        ----------
        session : Any
            ``mcp.ClientSession`` đã khởi tạo.
        tool_name : str
            Tên tool MCP.
        arguments : dict
            Tham số truyền cho tool.

        Returns
        -------
        Any
            JSON đã parse từ text content đầu tiên; chuỗi text nếu không phải JSON;
            hoặc object result của MCP SDK nếu không có text content.
        """
        result = await session.call_tool(tool_name, arguments)
        if result.content and hasattr(result.content[0], "text"):
            try:
                return json.loads(result.content[0].text)
            except Exception:
                return result.content[0].text
        return result

    # ── single-session full fetch (definition + data) ────────────────────────

    def fetch_export(
        self,
        survey_id: int,
        force_refresh: bool = True,
        chunk_limit: int = 500,
    ) -> tuple[dict, str]:
        """Trong 1 session: ``get_survey_definition`` + prepare + poll + đọc các chunk CSV.

        Bỏ được lần ``session.initialize()`` thừa mà đường legacy phải tốn khi lấy
        definition tách riêng khỏi luồng export. (``FetchStep`` hiện dùng
        ``export_csv`` chứ không gọi method này.)

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        force_refresh : bool, optional
            ``True`` (mặc định) → ép tạo job export mới thay vì dùng cache.
        chunk_limit : int, optional
            Số dòng mỗi chunk khi đọc CSV, mặc định 500.

        Returns
        -------
        tuple[dict, str]
            ``(definition_dict, csv_text)``.

        Raises
        ------
        RuntimeError
            Không có ``job_id``, job lỗi, hoặc job chưa ready sau 120 lần poll.
        """
        return asyncio.run(
            self._fetch_export_async(survey_id, force_refresh, chunk_limit)
        )

    async def _fetch_export_async(
        self,
        survey_id: int,
        force_refresh: bool = True,
        chunk_limit: int = 500,
        max_poll: int = 120,
        max_sleep: int = 60,
    ) -> tuple[dict, str]:
        """Bản async của ``fetch_export``: definition + prepare + poll + đọc chunk trong 1 session.

        Đọc chunk tối đa 2000 lần, dừng khi ``pagination.has_more`` false hoặc chunk
        là chuỗi thuần / dạng không nhận diện được. Xử lý các dạng chunk: ``csv`` /
        ``content`` (text), ``rows`` là list chuỗi, list mảng hoặc list dict (dict chỉ
        ghi header ở offset 0).

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        force_refresh : bool, optional
            Ép tạo job export mới, mặc định ``True``.
        chunk_limit : int, optional
            Số dòng mỗi chunk, mặc định 500.
        max_poll : int, optional
            Số lần poll trạng thái job tối đa, mặc định 120.
        max_sleep : int, optional
            Số giây chờ tối đa giữa 2 lần poll (``retry_after_seconds`` bị chặn trên
            bởi giá trị này; mặc định của server là 5), mặc định 60.

        Returns
        -------
        tuple[dict, str]
            ``(definition_dict, csv_text)``.

        Raises
        ------
        RuntimeError
            Không có ``job_id``, job có status ``"error"``, hoặc hết ``max_poll``.
        """
        import asyncio as _aio
        import csv as _csv
        import io as _io
        import logging as _log
        from mcp import ClientSession
        from mcp.client.streamable_http import streamablehttp_client

        _logger = _log.getLogger(__name__)
        headers = {"Authorization": f"Bearer {self.token}"}

        async with streamablehttp_client(self.url, headers=headers) as (r, w, _):
            async with ClientSession(r, w) as session:
                await session.initialize()

                # ── 1. definition ─────────────────────────────────────────────
                definition = await self._tool(
                    session, "get_survey_definition", {"survey_id": survey_id}
                )
                _logger.info("[fetch_export] definition loaded")

                # ── 2. trigger export job ─────────────────────────────────────
                prep = await self._tool(session, "prepare_survey_data_file", {
                    "survey_id": survey_id,
                    "format": "code",
                    "force_refresh": force_refresh,
                })
                job_id = prep.get("job_id")
                if not job_id:
                    _logger.debug("[fetch_export] prepare response: %s", prep)
                    raise RuntimeError("prepare_survey_data_file returned no job_id")
                _logger.info("[fetch_export] job_id=%s  status=%s", job_id, prep.get("status"))

                # ── 3. poll until ready ───────────────────────────────────────
                for _ in range(max_poll):
                    status_resp = await self._tool(
                        session, "get_survey_data_file_status", {"job_id": job_id}
                    )
                    status = status_resp.get("status", "")
                    _logger.info("[fetch_export] poll status=%s", status)
                    if status == "ready":
                        break
                    if status == "error":
                        _logger.debug("[fetch_export] job error response: %s", status_resp)
                        raise RuntimeError("Export job failed with status=error")
                    wait = min(int(status_resp.get("retry_after_seconds", 5)), max_sleep)
                    await _aio.sleep(wait)
                else:
                    raise RuntimeError(
                        f"Export job did not complete after {max_poll} polls"
                    )

                # ── 4. read all chunks ────────────────────────────────────────
                parts: list[str] = []
                offset = 0
                for chunk_num in range(1, 2001):
                    chunk = await self._tool(session, "read_survey_data_file", {
                        "job_id": job_id,
                        "file":   "data",
                        "offset": offset,
                        "limit":  chunk_limit,
                    })

                    if isinstance(chunk, str):
                        parts.append(chunk)
                        break

                    if isinstance(chunk, dict):
                        csv_text = chunk.get("csv") or chunk.get("content") or ""
                        rows_val = chunk.get("rows", [])
                        if csv_text:
                            parts.append(
                                csv_text if csv_text.endswith("\n") else csv_text + "\n"
                            )
                        elif rows_val:
                            if isinstance(rows_val[0], str):
                                parts.append("\n".join(rows_val) + "\n")
                            elif isinstance(rows_val[0], (list, dict)):
                                buf = _io.StringIO()
                                if isinstance(rows_val[0], dict):
                                    writer = _csv.DictWriter(
                                        buf, fieldnames=list(rows_val[0].keys())
                                    )
                                    if offset == 0:
                                        writer.writeheader()
                                    writer.writerows(rows_val)
                                else:
                                    writer = _csv.writer(buf)
                                    writer.writerows(rows_val)
                                parts.append(buf.getvalue())

                        pagination     = chunk.get("pagination", {})
                        rows_remaining = pagination.get("rows_remaining", 0)
                        has_more       = pagination.get("has_more", False)
                        next_offset    = pagination.get("next_offset", offset + chunk_limit)
                        _logger.info(
                            "[fetch_export] chunk %d: offset=%d  remaining=%d",
                            chunk_num, offset, rows_remaining,
                        )
                        if not has_more:
                            break
                        offset = next_offset
                    else:
                        break

        return definition, "".join(parts)

    def fetch_rows(
        self,
        survey_id: int,
        date_from: str = "2020-01-01",
        date_to: str = "2030-12-31",
        limit: int = 200,
        profile_status: list | None = None,
    ) -> tuple[dict, list[dict]]:
        """Trong 1 session: ``get_survey_definition`` + mọi trang ``get_survey_rows``.

        Bỏ được N lần ``session.initialize()`` thừa (mỗi trang 1 lần) của đường
        legacy gọi từng tool. ``FetchStep._fetch_rows`` dùng method này khi client có.

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        date_from : str, optional
            Ngày bắt đầu lọc (YYYY-MM-DD), mặc định ``"2020-01-01"``.
        date_to : str, optional
            Ngày kết thúc lọc (YYYY-MM-DD), mặc định ``"2030-12-31"``.
        limit : int, optional
            Số dòng mỗi trang, mặc định 200.
        profile_status : list | None, optional
            Lọc theo trạng thái profile (VD ``["approved"]``); ``None`` (mặc định) →
            không gửi tham số này, dùng mặc định của server.

        Returns
        -------
        tuple[dict, list[dict]]
            ``(definition_dict, rows_pages)``.
        """
        return asyncio.run(
            self._fetch_rows_async(survey_id, date_from, date_to, limit, profile_status)
        )

    async def _fetch_rows_async(
        self,
        survey_id: int,
        date_from: str = "2020-01-01",
        date_to: str = "2030-12-31",
        limit: int = 200,
        profile_status: list | None = None,
        max_pages: int = 500,
    ) -> tuple[dict, list[dict]]:
        """Bản async của ``fetch_rows``: lấy definition rồi lật trang ``get_survey_rows`` (``format="code"``).

        Dừng khi ``pagination.has_more`` false, khi trang trả 0 dòng (log warning),
        hoặc khi đạt ``max_pages`` (log warning). Offset tăng theo số dòng thực nhận.

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        date_from : str, optional
            Ngày bắt đầu (YYYY-MM-DD), mặc định ``"2020-01-01"``.
        date_to : str, optional
            Ngày kết thúc (YYYY-MM-DD), mặc định ``"2030-12-31"``.
        limit : int, optional
            Số dòng mỗi trang, mặc định 200.
        profile_status : list | None, optional
            Lọc trạng thái profile; ``None`` → không gửi tham số.
        max_pages : int, optional
            Số trang tối đa, mặc định 500.

        Returns
        -------
        tuple[dict, list[dict]]
            ``(definition_dict, rows_pages)``.
        """
        import logging as _log
        from mcp import ClientSession
        from mcp.client.streamable_http import streamablehttp_client

        _logger = _log.getLogger(__name__)
        headers = {"Authorization": f"Bearer {self.token}"}
        ps_args: dict = {}
        if profile_status is not None:
            ps_args["profile_status"] = profile_status

        async with streamablehttp_client(self.url, headers=headers) as (r, w, _):
            async with ClientSession(r, w) as session:
                await session.initialize()

                # ── 1. definition ─────────────────────────────────────────────
                definition = await self._tool(
                    session, "get_survey_definition", {"survey_id": survey_id}
                )
                _logger.info("[fetch_rows] definition loaded")

                # ── 2. paginate rows ──────────────────────────────────────────
                rows_pages: list[dict] = []
                page, offset = 1, 0
                while page <= max_pages:
                    rows_data = await self._tool(session, "get_survey_rows", {
                        "survey_id": survey_id,
                        "date_from": date_from,
                        "date_to":   date_to,
                        "format":    "code",
                        "offset":    offset,
                        "limit":     limit,
                        **ps_args,
                    })
                    rows_pages.append(rows_data)
                    count = len(rows_data.get("rows", []))
                    _logger.info("[fetch_rows] page %d: %d rows", page, count)

                    if not rows_data.get("pagination", {}).get("has_more"):
                        break
                    if count == 0:
                        _logger.warning(
                            "[fetch_rows] has_more=True but 0 rows — stopping"
                        )
                        break
                    offset += count
                    page   += 1
                else:
                    _logger.warning("[fetch_rows] Reached max_pages=%d", max_pages)

        return definition, rows_pages

    # ── single-session export (prepare + poll + read all chunks) ─────────────

    def export_csv(
        self,
        survey_id: int,
        force_refresh: bool = False,
        chunk_limit: int = 500,
    ) -> str:
        """Prepare + poll + đọc mọi chunk CSV trong **một** MCP session.

        Cách legacy mở 1 ``ClientSession`` mới (và gọi ``session.initialize()``) cho
        từng lời gọi tool — prepare, mỗi lần poll, mỗi lần đọc chunk. Với survey lớn
        cần hàng chục lần poll và hàng chục chunk, overhead cộng dồn lên tới hàng trăm
        giây và kích hoạt cơ chế chặn kết nối cũ 600 giây.

        Method này giữ transport mở cho toàn bộ luồng export, bỏ được chi phí
        ``initialize()`` mỗi lần gọi. ``FetchStep._fetch_export`` dùng method này khi
        client có.

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        force_refresh : bool, optional
            ``True`` → ép tạo job export mới; ``False`` (mặc định) → dùng cache TTL.
        chunk_limit : int, optional
            Số dòng mỗi chunk khi phải đọc theo chunk, mặc định 500.

        Returns
        -------
        str
            Text CSV đã ghép (UTF-8, không BOM).

        Raises
        ------
        RuntimeError
            Không có ``job_id``, job lỗi, hoặc job chưa ready sau 120 lần poll.
        """
        return asyncio.run(
            self._export_csv_async(survey_id, force_refresh, chunk_limit)
        )

    async def _export_csv_async(
        self,
        survey_id: int,
        force_refresh: bool = False,
        chunk_limit: int = 500,
        max_poll: int = 120,
        max_sleep: int = 60,
    ) -> str:
        """Bản async của ``export_csv``.

        Sau khi job ready, ưu tiên tải trực tiếp file data (1 HTTP request qua
        ``httpx``) nếu response có ``files`` với ``role == "data"`` và URL là https
        cùng host với endpoint MCP (chặn SSRF; host lạ → bỏ qua, log warning). Tải
        lỗi → log chỉ loại lỗi / HTTP status (không log exception đầy đủ để tránh lộ
        header Authorization) rồi quay về đọc chunk qua ``read_survey_data_file``
        (tối đa 2000 chunk, dừng khi ``has_more`` false).

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        force_refresh : bool, optional
            Ép tạo job export mới, mặc định ``False``.
        chunk_limit : int, optional
            Số dòng mỗi chunk, mặc định 500.
        max_poll : int, optional
            Số lần poll tối đa, mặc định 120.
        max_sleep : int, optional
            Số giây chờ tối đa giữa 2 lần poll, mặc định 60.

        Returns
        -------
        str
            Text CSV đã ghép.

        Raises
        ------
        RuntimeError
            Không có ``job_id``, job có status ``"error"``, hoặc hết ``max_poll``.
        """
        import asyncio as _aio
        import csv as _csv
        import io as _io
        import logging as _log
        from mcp import ClientSession
        from mcp.client.streamable_http import streamablehttp_client

        _logger = _log.getLogger(__name__)
        headers = {"Authorization": f"Bearer {self.token}"}

        async with streamablehttp_client(self.url, headers=headers) as (r, w, _):
            async with ClientSession(r, w) as session:
                await session.initialize()

                # ── 1. trigger export job ─────────────────────────────────────
                prep = await self._tool(session, "prepare_survey_data_file", {
                    "survey_id": survey_id,
                    "format": "code",
                    "force_refresh": force_refresh,
                })
                job_id = prep.get("job_id")
                if not job_id:
                    _logger.debug("[export_csv] prepare response: %s", prep)
                    raise RuntimeError("prepare_survey_data_file returned no job_id")
                _logger.info("[export_csv] job_id=%s  status=%s", job_id, prep.get("status"))

                # ── 2. poll until ready ───────────────────────────────────────
                for _ in range(max_poll):
                    status_resp = await self._tool(
                        session, "get_survey_data_file_status", {"job_id": job_id}
                    )
                    status = status_resp.get("status", "")
                    _logger.info("[export_csv] poll status=%s", status)
                    if status == "ready":
                        break
                    if status == "error":
                        _logger.debug("[export_csv] job error response: %s", status_resp)
                        raise RuntimeError("Export job failed with status=error")
                    wait = min(int(status_resp.get("retry_after_seconds", 5)), max_sleep)
                    await _aio.sleep(wait)
                else:
                    raise RuntimeError(
                        f"Export job did not complete after {max_poll} polls"
                    )

                # ── 3a. try direct download (1 HTTP request, skip chunk loop) ──
                _files = status_resp.get("files") or prep.get("files") or []
                _data_url = next(
                    (f.get("url") or f.get("download_url")
                     for f in _files
                     if isinstance(f, dict) and f.get("role") == "data"),
                    None,
                )
                if _data_url:
                    # SSRF guard: only allow downloads from the same host as the MCP endpoint
                    from urllib.parse import urlparse as _urlparse
                    _tp = _urlparse(self.url)
                    _dp = _urlparse(_data_url)
                    if _dp.scheme != "https" or _dp.hostname != _tp.hostname:
                        _logger.warning(
                            "[export_csv] untrusted download URL host=%s — skipping",
                            _dp.hostname,
                        )
                        _data_url = None
                if _data_url:
                    try:
                        import httpx as _httpx
                        _logger.info("[export_csv] direct download …")
                        _r = _httpx.get(
                            _data_url,
                            headers={"Authorization": f"Bearer {self.token}"},
                            timeout=120,
                        )
                        _r.raise_for_status()
                        _logger.info(
                            "[export_csv] direct download OK (%d bytes)", len(_r.content)
                        )
                        return _r.text
                    except Exception as _exc:
                        # Log only type + HTTP status code (never the full exception
                        # which may embed the Authorization header in error messages)
                        _status = getattr(getattr(_exc, "response", None), "status_code", None)
                        if _status is not None:
                            _logger.warning(
                                "[export_csv] direct download HTTP %d — falling back to chunks",
                                _status,
                            )
                        else:
                            _logger.warning(
                                "[export_csv] direct download failed (%s) — falling back to chunks",
                                type(_exc).__name__,
                            )

                # ── 3b. read all chunks (fallback) ────────────────────────────
                parts: list[str] = []
                offset = 0
                for chunk_num in range(1, 2001):
                    chunk = await self._tool(session, "read_survey_data_file", {
                        "job_id": job_id,
                        "file":   "data",
                        "offset": offset,
                        "limit":  chunk_limit,
                    })

                    if isinstance(chunk, str):
                        parts.append(chunk)
                        break

                    if isinstance(chunk, dict):
                        csv_text = chunk.get("csv") or chunk.get("content") or ""
                        rows_val = chunk.get("rows", [])

                        if csv_text:
                            parts.append(
                                csv_text if csv_text.endswith("\n") else csv_text + "\n"
                            )
                        elif rows_val:
                            if isinstance(rows_val[0], str):
                                parts.append("\n".join(rows_val) + "\n")
                            elif isinstance(rows_val[0], (list, dict)):
                                buf = _io.StringIO()
                                if isinstance(rows_val[0], dict):
                                    writer = _csv.DictWriter(
                                        buf, fieldnames=list(rows_val[0].keys())
                                    )
                                    if offset == 0:
                                        writer.writeheader()
                                    writer.writerows(rows_val)
                                else:
                                    writer = _csv.writer(buf)
                                    writer.writerows(rows_val)
                                parts.append(buf.getvalue())

                        pagination     = chunk.get("pagination", {})
                        rows_remaining = pagination.get("rows_remaining", 0)
                        has_more       = pagination.get("has_more", False)
                        next_offset    = pagination.get("next_offset", offset + chunk_limit)

                        _logger.info(
                            "[export_csv] chunk %d: offset=%d  remaining=%d",
                            chunk_num, offset, rows_remaining,
                        )

                        if not has_more:
                            break
                        offset = next_offset
                    else:
                        break

        return "".join(parts)

    def list_tools(self) -> list:
        """Liệt kê các tool MCP mà server QMe cung cấp (dùng để debug / kiểm tra kết nối).

        Returns
        -------
        list
            Danh sách object tool của MCP SDK (có ``name``, ``description``, ...).
        """
        return asyncio.run(self._list_tools_async())

    async def _list_tools_async(self) -> list:
        """Bản async của ``list_tools``: mở session, ``initialize()`` rồi ``list_tools()``.

        Returns
        -------
        list
            ``result.tools`` của MCP SDK.
        """
        from mcp import ClientSession
        from mcp.client.streamable_http import streamablehttp_client

        headers = {"Authorization": f"Bearer {self.token}"}
        async with streamablehttp_client(self.url, headers=headers) as (r, w, _):
            async with ClientSession(r, w) as session:
                await session.initialize()
                result = await session.list_tools()
                return result.tools

    # ── QMe tools ─────────────────────────────────────────────────────────────

    def get_survey_definition(self, survey_id: int) -> dict:
        """Gọi tool ``get_survey_definition`` — lấy định nghĩa survey (câu hỏi, lựa chọn, điều kiện).

        Parameters
        ----------
        survey_id : int
            QMe survey ID.

        Returns
        -------
        dict
            Response đã parse (nội dung lưu thành ``mcp/definition.json``).
        """
        return self._call("get_survey_definition", {"survey_id": survey_id})

    def get_survey_rows(self, survey_id: int,
                        date_from: str = "2020-01-01",
                        date_to: str = "2030-12-31",
                        offset: int = 0,
                        limit: int = 200,
                        format: str = "code",
                        profile_status: list | None = None) -> dict:
        """Gọi tool ``get_survey_rows`` — lấy 1 trang dữ liệu trả lời (chế độ rows cũ).

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        date_from : str, optional
            Ngày bắt đầu (YYYY-MM-DD), mặc định ``"2020-01-01"``.
        date_to : str, optional
            Ngày kết thúc (YYYY-MM-DD), mặc định ``"2030-12-31"``.
        offset : int, optional
            Vị trí dòng bắt đầu của trang, mặc định 0.
        limit : int, optional
            Số dòng mỗi trang, mặc định 200.
        format : str, optional
            ``"code"`` (mặc định, trả mã lựa chọn) hoặc ``"text"``.
        profile_status : list | None, optional
            Lọc trạng thái profile; ``None`` (mặc định) → không gửi tham số.

        Returns
        -------
        dict
            Response 1 trang (có ``rows`` và ``pagination``).
        """
        args: dict = {
            "survey_id": survey_id,
            "date_from": date_from,
            "date_to":   date_to,
            "format":    format,
            "offset":    offset,
            "limit":     limit,
        }
        if profile_status is not None:
            args["profile_status"] = profile_status
        return self._call("get_survey_rows", args)

    def prepare_survey_data_file(self, survey_id: int,
                                  format: str = "code",
                                  force_refresh: bool = False) -> dict:
        """Gọi tool ``prepare_survey_data_file`` — kích hoạt job export CSV bất đồng bộ.

        Parameters
        ----------
        survey_id : int
            QMe survey ID.
        format : str, optional
            ``"code"`` (mặc định) hoặc ``"text"``.
        force_refresh : bool, optional
            ``True`` → ép tạo file mới; ``False`` (mặc định) → dùng cache TTL.

        Returns
        -------
        dict
            ``{job_id, status, expires_at, files, ...}``.
        """
        return self._call("prepare_survey_data_file", {
            "survey_id":     survey_id,
            "format":        format,
            "force_refresh": force_refresh,
        })

    def get_survey_data_file_status(self, job_id: int) -> dict:
        """Gọi tool ``get_survey_data_file_status`` — kiểm tra trạng thái job export.

        Parameters
        ----------
        job_id : int
            ID job từ ``prepare_survey_data_file``.

        Returns
        -------
        dict
            ``{status ("pending"|"processing"|"ready"|"error"), retry_after_seconds, ...}``.
        """
        return self._call("get_survey_data_file_status", {"job_id": job_id})

    def read_survey_data_file(self, job_id: int,
                               file: str = "data",
                               offset: int = 0,
                               limit: int = 500) -> dict:
        """Gọi tool ``read_survey_data_file`` — đọc 1 chunk của file CSV đã chuẩn bị.

        Parameters
        ----------
        job_id : int
            ID job từ ``prepare_survey_data_file``.
        file : str, optional
            ``"data"`` (mặc định) hoặc ``"definition"``.
        offset : int, optional
            Vị trí dòng bắt đầu, mặc định 0.
        limit : int, optional
            Số dòng của chunk, mặc định 500.

        Returns
        -------
        dict
            ``{rows/csv, pagination: {has_more, next_offset, rows_remaining}}``.
        """
        return self._call("read_survey_data_file", {
            "job_id": job_id,
            "file":   file,
            "offset": offset,
            "limit":  limit,
        })
