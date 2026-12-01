"""Xuất JSON dạng "sẵn sàng vẽ chart" (chart_data.json) từ table_results.

Module này chuyển ``table_results`` của pipeline (định dạng bảng chéo — mỗi
table item gồm ``banner_cols`` + ``blocks``) thành một cấu trúc phẳng, mỗi câu
hỏi 1 entry kèm loại chart, danh sách choices, số liệu cột Total và các cột
breakdown. File kết quả ``chart_data.json`` được ``generate_pptx.py`` /
``surveyflow-pptx`` (appendix PPTX, Workflow D) và các công cụ trực quan hoá
khác đọc.

Được gọi bởi ``TableStep.render_chart_data()`` ngay sau khi tính bảng, nên
``chart_data.json`` luôn nằm cạnh ``datatable.xlsx`` trong thư mục version.
"""
from __future__ import annotations

import json
import re
from pathlib import Path


# ── Chart type heuristics ─────────────────────────────────────────────────────

def _detect_chart_type(answer_type: str, n_choices: int) -> str:
    """Suy ra loại chart cho 1 câu hỏi từ ``answer_type``.

    Được ``_process_stub`` gọi khi dựng entry câu hỏi trong chart_data.json.

    - MA / Matrix_MA → bar ngang (choices thường là lý do, có thể rất nhiều).
    - Mọi loại khác (SA, Matrix_SA, NUM, multiplenumber, ...) → donut + stacked
      bar, bất kể số lượng choice — mọi câu SA giờ luôn dùng layout donut/stack.

    Parameters
    ----------
    answer_type : str
        Loại câu hỏi trong metadata/block (VD ``"SA"``, ``"MA"``, ``"Matrix_MA"``).
    n_choices : int
        Số choice của câu hỏi. Hiện KHÔNG được dùng trong logic (giữ lại cho
        tương thích chữ ký — trước đây SA > 5 choices từng ra ``bar_vertical``).

    Returns
    -------
    str
        ``"bar_horizontal"`` hoặc ``"donut_stacked"``.
    """
    if answer_type in ("MA", "Matrix_MA"):
        return "bar_horizontal"
    return "donut_stacked"


# ── Scale-question detection (Vietnamese + English) ───────────────────────────

# Low/negative anchors expected in the lowest-code choice of an ordered rating
# scale. Substring match (anchors are multi-word, low false-positive risk).
_LIKERT_LOW = (
    # Vietnamese
    "hoàn toàn không", "rất không", "không hề", "cực kỳ không",
    "không bao giờ", "hoàn toàn phản đối", "không đồng ý",
    "không liên quan", "không hài lòng", "không quan trọng", "rất tệ",
    "chắc chắn không mua", "sẽ không mua", "không chắc",
    # English
    "not at all", "strongly disagree", "very dissatisfied", "extremely dis",
    "never", "completely disagree", "not at all likely",
    "not at all relevant", "very poor", "very unlikely", "not important",
    "definitely will not", "definitely won't", "definitely wont",
)

# High/positive anchors expected in the highest-code choice. Matched at a word
# boundary (start of string or preceded by a space) so "very" doesn't match
# "every".
_LIKERT_HIGH = (
    # Vietnamese
    "rất ", "hoàn toàn ", "cực kỳ ", "chắc chắn", "luôn luôn",
    "tuyệt vời", "xuất sắc", "vô cùng",
    # English
    "very ", "strongly agree", "extremely ", "completely ", "always",
    "excellent", "definitely", "highly ", "extremely likely",
)


def _detect_scale(choices: list) -> dict:
    """Phát hiện 1 tập choices (các dict ``{"code", "label"}``) có phải thang đo
    (rating scale) hay không.

    Dùng **code** của đáp án (không phải text label hay vị trí trong list) làm
    tín hiệu chính — thứ tự choice trong chart_data không đảm bảo đã sort tăng
    dần theo giá trị thang đo, và label có thể trộn số trơn với text neo đầy đủ
    chỉ ở 2 đầu (VD ``"3"``, ``"4"``, ``"2"``, ``"5 – Definitely will buy"``,
    ``"1 – Definitely won't buy"``). QMe không gắn tag câu thang đo, nên đây là
    heuristic, dùng được cho cả tiếng Việt lẫn tiếng Anh.

    Quy tắc: < 3 choices hoặc code không phải số nguyên → không phải thang đo;
    code phải là dãy số nguyên liên tiếp (1–5, 0–10, 1–10...) bất kể thứ tự
    liệt kê; > 11 điểm → luôn ``"numeric"``; còn lại → ``"likert"`` nếu label
    code nhỏ nhất chứa 1 neo thấp (``_LIKERT_LOW``, khớp substring) VÀ label
    code lớn nhất chứa 1 neo cao (``_LIKERT_HIGH``, khớp ở ranh giới từ), ngược
    lại ``"numeric"``.

    Lưu ý: hiện không có chỗ nào trong package gọi hàm này (scale_class giờ do
    Claude phân loại ở Step 3b và đọc từ metadata.json).

    Parameters
    ----------
    choices : list
        Danh sách dict ``{"code": ..., "label": ...}`` của câu hỏi.

    Returns
    -------
    dict
        ``{"is_scale": bool, "scale_type": "likert" | "numeric" | None,
        "points": int}`` — ``points`` = số choice.
    """
    n = len(choices)
    if n < 3:
        return {"is_scale": False, "scale_type": None, "points": n}

    try:
        codes = [int(c["code"]) for c in choices]
    except (ValueError, TypeError, KeyError):
        return {"is_scale": False, "scale_type": None, "points": n}

    # Codes must be a contiguous integer range (e.g. 1–5, 0–10, 1–10, …),
    # regardless of what order the choices happen to be listed in.
    if sorted(codes) != list(range(min(codes), min(codes) + n)):
        return {"is_scale": False, "scale_type": None, "points": n}

    if n > 11:
        return {"is_scale": True, "scale_type": "numeric", "points": n}

    by_code = sorted(choices, key=lambda c: int(c["code"]))
    low_label  = str(by_code[0]["label"]).strip().lower()
    high_label = " " + str(by_code[-1]["label"]).strip().lower()
    low  = any(a in low_label for a in _LIKERT_LOW)
    high = any((" " + a) in high_label for a in _LIKERT_HIGH)
    scale_type = "likert" if (low and high) else "numeric"
    return {"is_scale": True, "scale_type": scale_type, "points": n}


# ── Block processor ───────────────────────────────────────────────────────────

def _process_stub(block: dict, total_idx: int | None, breakdown_groups: dict,
                   scale_by_label: dict | None = None) -> dict | None:
    """Chuyển 1 StubBlock (dạng dict từ ``to_dict()``) thành 1 entry câu hỏi
    trong chart_data.json.

    Được ``export_chart_data`` gọi cho mỗi block ``"stub"``, mỗi sub-block của
    ``"ranking"`` (đã ghép mã/label câu cha) và mỗi sub-block của ``"row_group"``.

    Hành vi đặc biệt:

    - Choices lấy từ các row ``percent`` có ``code``, giữ đúng thứ tự.
    - Câu NPS (có row ``nps``) luôn dùng 3 group cố định (Promoters/Passives/
      Detractors) làm choices thay cho từng code.
    - Group range/bucket — NUM dùng ``num_quantile`` hoặc câu có ``"choices"``
      ẩn hết code riêng lẻ, chỉ hiện group: nếu KHÔNG có row percent nào nhưng
      CÓ row ``group`` thì dùng các group làm choices (code = chỉ số "0","1",...)
      — nếu không, câu sẽ có 0 choice và âm thầm biến mất khỏi appendix (không
      có slide nào). Các group này giữ nguyên thứ tự (``preserve_order``).
    - multiplenumber: row ``percent`` là TỶ LỆ trả lời (% người nhập bất kỳ giá
      trị cho category — không cộng thành 100%), không dùng được cho donut/
      stack 100%. Row ``mean`` dùng công thức mẫu số chung (xem
      table_generator.py) nên cộng lại đúng bằng tổng cố định ở cấp respondent
      (10, 100, ...) → normalize thành tỷ lệ trên 1 và dùng làm percents, để
      multiplenumber render donut+stack y như SA-Ordinal (tỷ trọng mỗi category
      trong phân bổ trung bình). Đồng thời bỏ overlay "Mean: X" ở lỗ donut, vì
      mỗi category có mean riêng — hiển thị 1 trong số đó như "mean của câu" sẽ
      gây hiểu nhầm.
    - ``scale_class``/``scale_high_code`` tra theo ``block["question"]`` (mã
      ngắn, VD "C4") chứ không theo ``label`` — ``label`` là nhãn hiển thị của
      stub, fallback sang toàn văn câu hỏi (question_i18n) khi stub không đặt
      nhãn riêng, nên hiếm khi khớp field ``label`` ngắn của metadata.

    Parameters
    ----------
    block : dict
        StubBlock đã serialize: ``question``, ``label``, ``answer_type``,
        ``rows`` (mỗi row có ``row_type``, ``code``, ``label``, ``values``,
        ``counts``).
    total_idx : int | None
        Chỉ số cột Total trong ``banner_cols`` (cột có ``is_total``); None =
        không có cột Total → ``"total"`` của câu là ``{}``.
    breakdown_groups : dict
        ``{group_label: [banner_col_dict, ...]}`` — các cột không phải Total,
        nhóm theo ``group_label`` (giữ thứ tự), mỗi dict có thêm key ``_idx`` =
        chỉ số cột gốc.
    scale_by_label : dict | None
        ``{MÃ_CÂU_HỎI_VIẾT_HOA: {"scale_class", "scale_high_code"}}`` dựng từ
        metadata.json (gồm cả sub_questions của matrix). Mặc định None = không
        có thông tin thang đo.

    Returns
    -------
    dict | None
        Entry câu hỏi gồm ``question``, ``label``, ``answer_type``,
        ``chart_type``, ``scale_class``, ``scale_high_code``, ``is_nps``,
        ``preserve_order``, ``choices``, ``total`` (``{"base", "percents",
        "mean"?, "nps"?}``) và ``breakdowns`` (``[{"group_label", "columns":
        [...]}]``). Trả None nếu block không có row hoặc không có choice dùng
        được (VD block chỉ có stat).
    """
    rows: list[dict] = block.get("rows", [])
    if not rows:
        return None

    answer_type = block.get("answer_type", "SA")

    # Collect choices from individual percent rows, preserving order.
    choices: list[dict] = []
    for row in rows:
        if row.get("row_type") == "percent" and row.get("code") is not None:
            choices.append({"code": str(row["code"]), "label": row["label"]})

    base_row = next((r for r in rows if r.get("row_type") == "base"), None)
    nps_row  = next((r for r in rows if r.get("row_type") == "nps"), None)
    group_rows = [r for r in rows if r.get("row_type") == "group"]

    # NPS (Step 3c: "nps" stat + Promoters/Passives/Detractors groups) always
    # uses its 3 fixed groups instead of individual codes.
    #
    # Range/bucket groups — NUM using "num_quantile" (see CLAUDE.md Step 4
    # NUM defaults), or any question whose "choices" config hides every
    # individual code and shows only group summaries: when there are NO
    # percent rows of its own but there ARE "group" rows, use those groups
    # as the chart's choice list — otherwise the question has zero choices
    # and would silently vanish from the appendix (no slide at all).
    use_group_as_choices = bool(nps_row) or (not choices and bool(group_rows))
    if use_group_as_choices:
        choices = [{"code": str(i), "label": row["label"]} for i, row in enumerate(group_rows)]

    # multiplenumber (budget-allocation style questions, e.g. "how much did
    # you spend on each category"): "percent" rows are response RATES (% who
    # entered ANY value for that category — don't sum to 100%), not a valid
    # donut/100%-stack source. "mean" rows use a common-denominator formula
    # (see table_generator.py Step 3c) that DOES sum to the respondent-level
    # constant total by design (10, 100, whatever the survey enforces) —
    # normalize them to fractions-of-1 and use THOSE as the chart's percents
    # instead, so multiplenumber renders as donut+stack exactly like an
    # SA-Ordinal question (per-category share of the average allocation).
    mean_rows_by_code: dict[str, dict] = {}
    if answer_type == "multiplenumber":
        mean_rows_by_code = {
            str(r["code"]): r for r in rows
            if r.get("row_type") == "mean" and r.get("code") is not None
        }
        if mean_rows_by_code:
            label_by_code = {c["code"]: c["label"] for c in choices}
            choices = [
                {"code": code, "label": label_by_code.get(code, r["label"])}
                for code, r in mean_rows_by_code.items()
            ]

    if not choices:
        return None

    def _base_at(idx: int) -> int:
        """Base (count của row ``base``) tại cột ``idx``; 0 nếu không có row base hoặc thiếu cột."""
        if base_row is None:
            return 0
        c = base_row.get("counts", [])
        return int(c[idx]) if idx < len(c) else 0

    def _stat_at(row: dict | None, idx: int) -> float | None:
        """Giá trị stat của ``row`` (VD mean/nps) tại cột ``idx``, làm tròn 2 số; None nếu ``row`` None hoặc thiếu cột."""
        if row is None:
            return None
        vals = row.get("values", [])
        return round(float(vals[idx]), 2) if idx < len(vals) else None

    def _percents_at(idx: int) -> dict[str, float]:
        """``{code: tỷ lệ}`` tại cột ``idx``: mean đã normalize (multiplenumber), % group (NPS/bucket) hoặc % từng code."""
        out: dict[str, float] = {}
        if mean_rows_by_code:
            raw = {code: (r.get("values", [])[idx] if idx < len(r.get("values", [])) else 0.0)
                   for code, r in mean_rows_by_code.items()}
            total = sum(raw.values())
            for code, v in raw.items():
                out[code] = round(v / total, 4) if total else 0.0
            return out
        if use_group_as_choices:
            for i, row in enumerate(group_rows):
                vals = row.get("values", [])
                out[str(i)] = round(float(vals[idx]), 4) if idx < len(vals) else 0.0
            return out
        for row in rows:
            if row.get("row_type") == "percent" and row.get("code") is not None:
                vals = row.get("values", [])
                v = float(vals[idx]) if idx < len(vals) else 0.0
                out[str(row["code"])] = round(v, 4)
        return out

    # A single scalar "Mean: X" donut-hole overlay (Step 3c, SA/Matrix_SA
    # Ordinal / NUM) only makes sense when there's exactly one mean value for
    # the whole question. multiplenumber has one mean PER CATEGORY (already
    # used as the percents source above) — showing any one of them as if it
    # were "the" question's mean would be misleading, so skip the scalar
    # overlay entirely for multiplenumber.
    mean_row = None if mean_rows_by_code else next(
        (r for r in rows if r.get("row_type") == "mean"), None)

    def _col_data(idx: int) -> dict:
        """Dữ liệu 1 cột ``idx``: ``{"base", "percents"}`` + ``"mean"``/``"nps"`` nếu có."""
        data ={"base": _base_at(idx), "percents": _percents_at(idx)}
        mean_v = _stat_at(mean_row, idx)
        if mean_v is not None:
            data["mean"] = mean_v
        nps_v = _stat_at(nps_row, idx)
        if nps_v is not None:
            data["nps"] = nps_v
        return data

    # Total column
    total_data: dict = {}
    if total_idx is not None:
        total_data = _col_data(total_idx)

    # Breakdown groups (non-total banner columns, grouped by group_label)
    breakdowns: list[dict] = []
    for group_label, cols in breakdown_groups.items():
        columns = []
        for bc in cols:
            idx = bc["_idx"]
            columns.append({"label": bc.get("label", ""), **_col_data(idx)})
        breakdowns.append({"group_label": group_label, "columns": columns})

    # Match on `question` (short code, e.g. "C4") not `label` — `label` is the
    # datatable stub's display label, which falls back to the FULL question
    # text (question_i18n) when the stub doesn't set a custom one, so it
    # rarely matches metadata's short `label` field used as the lookup key.
    scale_info = (scale_by_label or {}).get(block.get("question", "").upper(), {})
    return {
        "question":   block.get("question", ""),
        "label":      block.get("label", ""),
        "answer_type": answer_type,
        "chart_type": _detect_chart_type(answer_type, len(choices)),
        "scale_class":     scale_info.get("scale_class"),
        "scale_high_code": scale_info.get("scale_high_code"),
        "is_nps":     bool(nps_row),
        # Range/bucket groups (NUM num_quantile / all-hidden "choices") must
        # keep their natural emitted order (e.g. ascending age bands) rather
        # than being re-sorted by Total percent like a Nominal SA question.
        "preserve_order": use_group_as_choices and not nps_row,
        "choices":    choices,
        "total":      total_data,
        "breakdowns": breakdowns,
    }


# ── Slide title override ──────────────────────────────────────────────────────
#
# `datatable.json` stub entries may carry an optional user-authored "title" —
# a short summary to show as the slide's headline instead of the (often long,
# verbatim survey-wording) question label. It's authored on the stub config
# (the file Claude/the user actually edits), not on chart_data.json directly,
# then flattened here into a question-code → title map and attached to each
# exported question by matching codes — see _lookup_title for how a title set
# once on a matrix/ranking parent question covers every row/rank slide it
# expands into.

def _flatten_stub_titles(stub_configs: list[dict]) -> dict[str, str]:
    """Dựng map mã câu hỏi (viết hoa) → title từ cấu hình stub của datatable.json.

    Lấy field ``"title"`` của từng stub entry, cộng thêm 1 cấp ``"items"`` của
    row_group (mỗi item cũng là 1 config dạng stub có ``"question"``/``"title"``
    riêng). Entry không có title hoặc không có question bị bỏ qua. Được
    ``export_chart_data`` gọi cho mỗi table item.

    Parameters
    ----------
    stub_configs : list[dict]
        Mảng ``"stub"`` của 1 table item (lấy từ ``table_results[i]["stub"]``).

    Returns
    -------
    dict[str, str]
        ``{MÃ_CÂU_HỎI: title}``.
    """
    out: dict[str, str] = {}
    for sc in stub_configs:
        title = sc.get("title")
        q = str(sc.get("question", "")).strip().upper()
        if title and q:
            out[q] = title
        for item in sc.get("items", []) or []:
            i_title = item.get("title")
            i_q = str(item.get("question", "")).strip().upper()
            if i_title and i_q:
                out[i_q] = i_title
    return out


_ROW_SUFFIX_RE  = re.compile(r"_R\d+$")
_RANK_SUFFIX_RE = re.compile(r"-(RANK\s*\d+|OVERALL)$")


def _lookup_title(title_by_qcode: dict[str, str], question_code: str) -> str | None:
    """Tra title của 1 câu hỏi trong map, có fallback sang mã câu cha.

    Khớp chính xác trước; nếu không có thì bỏ hậu tố dòng matrix ở cuối
    (``"_R10"``) hoặc hậu tố sub-block ranking (``"-Rank 1"``/``"-Overall"``)
    rồi thử lại với mã câu cha — nhờ vậy 1 title đặt một lần trên stub entry
    matrix/ranking áp dụng cho MỌI slide row/rank mà câu đó sinh ra, không chỉ 1.

    Parameters
    ----------
    title_by_qcode : dict[str, str]
        Map ``{MÃ_CÂU_HỎI_VIẾT_HOA: title}`` (từ ``_flatten_stub_titles`` hoặc
        ``_flatten_meta_titles``).
    question_code : str
        Mã câu hỏi của entry trong chart_data (VD ``"Q17_r10"``,
        ``"Q27_2-Rank 1"``); so khớp không phân biệt hoa/thường.

    Returns
    -------
    str | None
        Title tìm được, hoặc None.
    """
    q = str(question_code or "").strip().upper()
    if q in title_by_qcode:
        return title_by_qcode[q]
    base = _RANK_SUFFIX_RE.sub("", _ROW_SUFFIX_RE.sub("", q))
    return title_by_qcode.get(base)


def _flatten_meta_titles(metadata: dict | None, lang: str) -> dict[str, str]:
    """Dựng map mã câu hỏi (viết hoa) → title từ ``title_i18n`` (do AI tóm tắt)
    trong metadata.json (xem CLAUDE.md Step 3a).

    Đây là nguồn fallback cho ``"title"`` khi stub config không đặt title —
    giống hệt cách ``"label"`` fallback sang ``question_i18n`` của metadata
    trong table_generator.py. Sub_questions của matrix có ``title_i18n`` riêng
    (title câu cha + row label, đã ghép sẵn ở Step 3a), nên ở đây không cần bỏ
    hậu tố — chỉ fallback hậu tố ranking của ``_lookup_title`` mới cần.
    Ngôn ngữ chọn theo thứ tự: ``lang`` → ``"en"`` → ``"vi"``. Được
    ``export_chart_data`` gọi 1 lần.

    Parameters
    ----------
    metadata : dict | None
        Nội dung metadata.json (``context["metadata"]``); None/rỗng → trả ``{}``.
    lang : str
        Ngôn ngữ ưu tiên khi đọc ``title_i18n`` (VD ``"vi"``, ``"en"``).

    Returns
    -------
    dict[str, str]
        ``{MÃ_CÂU_HỎI: title}`` cho câu cha lẫn sub_questions có title_i18n.
    """
    out: dict[str, str] = {}
    if not metadata:
        return out

    def _add(label: str | None, title_i18n: dict | None) -> None:
        """Ghi title theo ngôn ngữ ưu tiên của ``title_i18n`` vào map với key ``label`` viết hoa (bỏ qua nếu thiếu)."""
        if not label or not title_i18n:
            return
        text = title_i18n.get(lang) or title_i18n.get("en") or title_i18n.get("vi")
        if text:
            out[str(label).strip().upper()] = text

    for meta in metadata.get("questions", {}).values():
        _add(meta.get("label"), meta.get("title_i18n"))
        for sub in (meta.get("sub_questions") or {}).values():
            _add(sub.get("label"), sub.get("title_i18n"))
    return out


# ── Main export function ──────────────────────────────────────────────────────

def export_chart_data(
    table_results: list[dict],
    output_dir: Path,
    survey_name: str = "",
    version: str = "",
    metadata: dict | None = None,
    lang: str = "vi",
) -> str:
    """Chuyển table_results → chart_data.json và ghi vào ``output_dir``.

    Được ``TableStep.render_chart_data()`` gọi sau ``compute()``. Với mỗi table
    item: xác định cột Total (``is_total``), nhóm các cột còn lại theo
    ``group_label``, rồi chuyển từng block thành entry câu hỏi qua
    ``_process_stub``:

    - ``"stub"`` → 1 entry.
    - ``"ranking"`` → 1 entry cho mỗi sub-block. Sub-block (theo vị trí "Rank 1",
      "Rank 2", … hoặc 1 block phẳng "any rank") không mang mã/nội dung câu
      ranking gốc (chỉ RankingBlock cha có: ``"question"="Q27_2"``,
      ``"label"``=toàn văn), nên mỗi slide sẽ chỉ hiện "RANK1." / "Rank 1" mà
      không liên kết về câu gốc. Vì vậy ghép mã + label câu cha vào từng
      sub-block trước khi render, VD ``"Q27_2-Rank 1"`` / ``"Q27_2-Overall"``.
      Với ``any_rank``, các row là "% xếp hạng ở BẤT KỲ vị trí nào" — mỗi item 1
      % độc lập (không loại trừ nhau, không cộng 100%) — cùng dạng câu MA, nên
      gán ``answer_type="MA"`` để chart/label như MA (bar), không phải donut.
    - ``"row_group"`` → 1 entry cho mỗi sub-block.

    Title của mỗi entry: title do stub đặt (datatable.json) thắng nếu có; nếu
    không thì fallback sang ``title_i18n`` (AI tóm tắt) trong metadata.json —
    cùng kiểu override-rồi-fallback mà ``"label"`` dùng với ``question_i18n``.
    Entry được dựng lại (không sửa tại chỗ) để ``"title"`` nằm ngay sau
    ``"question"`` trong JSON thay vì bị nối ở cuối.

    Parameters
    ----------
    table_results : list[dict]
        ``context["table_results"]`` từ pipeline (xem ``TableStep.compute``):
        mỗi item có ``table_index``, ``title``, ``sub_title``, ``banner_cols``,
        ``blocks``, ``stub``, ``appendix_format``, ``appendix_logo``,
        ``is_appendix``.
    output_dir : Path
        Thư mục ghi chart_data.json (tự tạo nếu chưa có) — thường là thư mục
        version, cạnh datatable.xlsx.
    survey_name : str
        Tên survey, nhúng vào JSON để tham chiếu. Mặc định ``""``.
    version : str
        Chuỗi version của pipeline (VD ``"v1"``). Mặc định ``""``.
    metadata : dict | None
        ``context["metadata"]`` — dùng để tra ``scale_class`` (``"Ordinal"``/
        ``"Nominal"``, Claude phân loại ở CLAUDE.md Step 3b) và
        ``scale_high_code`` của từng câu SA/Matrix_SA theo mã câu hỏi (gồm cả
        sub_questions của matrix, vì block của từng row matrix được key theo mã
        sub-question, không phải mã câu cha), và ``title_i18n`` (Step 3a) làm
        nguồn fallback cho ``"title"`` khi stub config (datatable.json) không
        đặt. Mặc định None.
    lang : str
        Ngôn ngữ hiển thị của lần chạy này (VD ``"vi"``/``"en"``) — nhúng vào
        JSON để generate_pptx.py chọn tag section đúng ngôn ngữ cho format
        ``"default"`` (``"PHỤ LỤC"`` hay ``"APPENDIX"``) mà không cần flag CLI
        riêng, và chọn ngôn ngữ ``title_i18n`` để fallback. Mặc định ``"vi"``.

    Returns
    -------
    str
        Đường dẫn file chart_data.json đã ghi (``str(output_dir /
        "chart_data.json")``). JSON gồm ``survey``, ``version``, ``lang``,
        ``tables`` (mỗi table: ``table_index``, ``title``, ``sub_title``,
        ``appendix_format``, ``appendix_logo``, ``is_appendix``,
        ``questions``).
    """
    scale_by_label: dict[str, dict] = {}
    if metadata:
        def _add(label: str | None, sc: str | None, high_code) -> None:
            """Ghi ``{"scale_class": sc, "scale_high_code": high_code}`` vào ``scale_by_label`` với key ``label`` viết hoa (chỉ khi có cả label và sc)."""
            if label and sc:
                scale_by_label[label.upper()] = {
                    "scale_class": sc, "scale_high_code": high_code,
                }

        for meta in metadata.get("questions", {}).values():
            _add(meta.get("label"), meta.get("scale_class"), meta.get("scale_high_code"))
            # Matrix questions: sub_questions (one per row, e.g. "A4_r1") carry
            # their own scale_class/scale_high_code, since chart_data blocks
            # for matrix rows are keyed by the sub-question's code, not the
            # parent's.
            for sub in (meta.get("sub_questions") or {}).values():
                _add(sub.get("label"), sub.get("scale_class"), sub.get("scale_high_code"))

    title_by_meta = _flatten_meta_titles(metadata, lang)

    tables_out: list[dict] = []

    for tr in table_results:
        banner_cols: list[dict] = tr.get("banner_cols", [])
        blocks:      list[dict] = tr.get("blocks", [])

        # Identify total column index; group remaining cols by group_label (order-preserving)
        total_idx: int | None = None
        breakdown_groups: dict[str, list[dict]] = {}

        for i, bc in enumerate(banner_cols):
            if bc.get("is_total"):
                total_idx = i
            else:
                g = bc.get("group_label", "")
                bc_entry = {**bc, "_idx": i}
                breakdown_groups.setdefault(g, []).append(bc_entry)

        if total_idx is None and tr.get("is_appendix"):
            import logging as _logging
            _logging.getLogger(__name__).warning(
                "chart_data: table '%s' has no global Total column (any banner entry with "
                "\"show_total\" hides it) — the appendix needs Total, so this table will "
                "produce no slides. Remove show_total or add a plain {\"label\": \"Total\"} "
                "table for the appendix.", tr.get("sub_title") or tr.get("title", ""))

        title_by_qcode = _flatten_stub_titles(tr.get("stub", []))

        questions_out: list[dict] = []

        def _append(q: dict | None) -> None:
            """Gắn ``"title"`` (stub trước, metadata sau) ngay sau ``"question"`` rồi thêm ``q`` vào ``questions_out``; bỏ qua nếu ``q`` rỗng/None."""
            if not q:
                return
            # Stub-authored title (datatable.json) wins if set; otherwise fall
            # back to metadata.json's AI-summarized title_i18n — same
            # override-then-fallback pattern "label" already uses against
            # question_i18n. Rebuilt (not mutated) so "title" lands right
            # after "question" in the JSON, not appended at the end.
            code = q.get("question", "")
            title = _lookup_title(title_by_qcode, code) or _lookup_title(title_by_meta, code)
            q = {"question": code, "title": title,
                 **{k: v for k, v in q.items() if k not in ("question", "title")}}
            questions_out.append(q)

        for block in blocks:
            btype = block.get("type", "stub")
            if btype == "stub":
                q = _process_stub(block, total_idx, breakdown_groups, scale_by_label)
                _append(q)
            elif btype == "ranking":
                # Sub-blocks are per-rank-position ("Rank 1", "Rank 2", …) or a
                # single flat "any rank" block — neither carries the actual
                # ranking question's own code/wording (only the parent
                # RankingBlock does: "question"="Q27_2", "label"=full text),
                # so each slide would otherwise show just "RANK1." / "Rank 1"
                # with no link back to the source question. Combine the
                # parent's question code + label onto every sub-block before
                # rendering, e.g. "Q27_2-Rank 1".
                parent_q     = block.get("question", "")
                parent_label = block.get("label", "")
                mode = block.get("mode", "rank_dist")
                for rank_num, sub in enumerate(block.get("sub_blocks", []), start=1):
                    suffix = f"Rank {rank_num}" if mode == "rank_dist" else "Overall"
                    sub = {
                        **sub,
                        "question": f"{parent_q}-{suffix}" if parent_q else suffix,
                        "label": f"{parent_label} — {suffix}" if parent_label else suffix,
                    }
                    if mode == "any_rank":
                        # any_rank's rows are "% ranked at ANY position", one
                        # independent percent per item (not mutually
                        # exclusive, don't sum to 100%) — same shape as an MA
                        # question, so it must chart/label as MA (bar chart),
                        # not the donut used for the per-rank-position blocks.
                        sub["answer_type"] = "MA"
                    q = _process_stub(sub, total_idx, breakdown_groups, scale_by_label)
                    _append(q)
            elif btype == "row_group":
                for sub in block.get("sub_blocks", []):
                    q = _process_stub(sub, total_idx, breakdown_groups, scale_by_label)
                    _append(q)

        tables_out.append({
            "table_index":     tr.get("table_index", 0),
            "title":           tr.get("title", ""),
            "sub_title":       tr.get("sub_title", ""),
            "appendix_format": tr.get("appendix_format", "default"),
            "appendix_logo":   tr.get("appendix_logo", "acecook"),
            "is_appendix":     bool(tr.get("is_appendix")),
            "questions":       questions_out,
        })

    result = {
        "survey":  survey_name,
        "version": version,
        "lang":    lang,
        "tables":  tables_out,
    }

    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / "chart_data.json"
    out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return str(out_path)
