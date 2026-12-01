"""Đánh giá vector hoá (theo cả DataFrame) các điều kiện show_condition / contradiction trên rawdata.

Được ``QualityStep`` dùng để xác định với từng respondent: câu hỏi có nên hiển thị
không, có câu trả lời không, luật mâu thuẫn nào bị kích hoạt, và mô tả điều kiện
dưới dạng chuỗi dễ đọc cho báo cáo.

Cấu trúc 1 condition node (đã dịch sang label câu hỏi):

- Node gộp: ``{"condition": "AND" | "OR", "rules": [node, ...]}``
- Node lá: ``{"question": "<label>", "operator": "...", "codes": [...]}`` (so sánh lựa
  chọn), ``{"question": ..., "operator": ..., "value": ...}`` (so sánh số / count),
  ``{"question": ..., "operator": ..., "compare_question": "<label khác>"}`` (so
  sánh 2 câu), kèm tuỳ chọn ``ignore_no_data`` (0/1).
"""
from __future__ import annotations

from typing import Any

import pandas as pd


# ── Public helpers ─────────────────────────────────────────────────────────────

def build_label_to_q(questions: dict[str, dict]) -> dict[str, dict]:
    """Dựng dict ``{label câu hỏi: q_meta}`` từ dict ``questions`` của metadata.

    Gồm cả câu cấp cao nhất lẫn các sub-question của câu matrix, để khi đánh giá
    điều kiện có thể tra được các id ghép như ``"Q10_r1"``. ``QualityStep.run`` gọi
    1 lần rồi truyền kết quả vào các hàm ``eval_*`` / ``describe_trigger``.

    Parameters
    ----------
    questions : dict[str, dict]
        ``metadata["questions"]`` — key là question id, value là metadata câu hỏi
        (có ``label``, có thể có ``sub_questions``).

    Returns
    -------
    dict[str, dict]
        Map label → metadata câu hỏi / sub-question (entry không có ``label`` bị bỏ qua).
    """
    label_map: dict[str, dict] = {}
    for q in questions.values():
        if "label" in q:
            label_map[q["label"]] = q
        # Matrix sub-questions (nested under sub_questions dict)
        for sq in q.get("sub_questions", {}).values():
            if "label" in sq:
                label_map[sq["label"]] = sq
    return label_map


def eval_condition_vec(
    node: "dict | list",
    df: pd.DataFrame,
    label_to_q: dict[str, dict],
) -> pd.Series:
    """Đánh giá đệ quy 1 condition node (đã dịch sang label) trên toàn bộ DataFrame.

    ``QualityStep.run`` gọi cho show_condition và contradiction rules;
    ``describe_trigger`` gọi lại cho từng nhánh con.

    Xử lý:

    - Node rỗng → mọi dòng ``True``.
    - Node gộp AND / OR (``condition`` + ``rules``; ``rules`` rỗng → mọi dòng ``True``).
    - Node lá: ``is_null`` / ``is_not_null`` (dựa trên ``has_answer_vec``);
      ``compare_question`` (so với câu khác); operator ``count_*`` (đếm số lựa chọn MA);
      ``codes`` (so sánh lựa chọn SA/MA); còn lại là so sánh số với ``value``.
    - Label câu hỏi không có trong ``label_to_q`` → mọi dòng ``False``.
    - ``ignore_no_data`` = 0 (mặc định) → dòng không có câu trả lời luôn ``False``
      (tránh ``not_in`` / ``not_equal``... kích hoạt trên giá trị rỗng); 1 → giữ
      nguyên kết quả.

    Parameters
    ----------
    node : dict | list
        Condition node (gộp hoặc lá), xem module docstring; list các rule ở cấp
        ngoài cùng (VD ``contradiction_settings.rules``) = AND ngầm định.
    df : pandas.DataFrame
        Rawdata của toàn bộ respondent.
    label_to_q : dict[str, dict]
        Map label → metadata câu hỏi, từ ``build_label_to_q``.

    Returns
    -------
    pandas.Series
        Series bool cùng index với ``df`` — ``True`` nghĩa là dòng đó thoả điều kiện.
    """
    if not node:
        return pd.Series(True, index=df.index)

    if isinstance(node, list):
        # A top-level list of rules (contradiction_settings.rules can be one)
        # is an implicit AND — previously this raised AttributeError and the
        # contradiction check was silently skipped.
        result = pd.Series(True, index=df.index)
        for r in node:
            result = result & eval_condition_vec(r, df, label_to_q)
        return result

    if "condition" in node:
        logic = node["condition"].upper()
        rules = node.get("rules") or []
        if not rules:
            return pd.Series(True, index=df.index)
        masks = [eval_condition_vec(r, df, label_to_q) for r in rules]
        result = masks[0]
        for m in masks[1:]:
            result = (result & m) if logic == "AND" else (result | m)
        return result

    # ── Leaf ──────────────────────────────────────────────────────────────
    q_label  = node.get("question", "")
    operator = node.get("operator", "")
    q_meta   = label_to_q.get(q_label)

    if q_meta is None:
        return pd.Series(False, index=df.index)

    atype    = q_meta.get("answer_type", "")
    raw_cols: list[str] = q_meta.get("rawdata_columns") or [q_meta.get("label", q_label)]

    if operator in ("is_not_null", "is_null"):
        has_ans = has_answer_vec(q_meta, df)
        return has_ans if operator == "is_not_null" else ~has_ans

    if "compare_question" in node:
        result = _eval_compare_question(node["compare_question"], operator, raw_cols, df, label_to_q)
    elif operator.startswith("count_"):
        result = _eval_count(node.get("value"), operator, atype, raw_cols, df)
    elif "codes" in node:
        result = _eval_select(node["codes"], operator, atype, raw_cols, df)
    else:
        result = _eval_numeric(node.get("value"), operator, raw_cols, df)

    # ignore_no_data: 0 → condition is False when respondent has no answer
    # (prevents "not_in", "not_equal" etc. from triggering on null values)
    if node.get("ignore_no_data", 0) == 0:
        result = result & has_answer_vec(q_meta, df)

    return result


_MATRIX_TYPES = {"Matrix_SA", "Matrix_MA", "Matrix_NUM"}


def has_answer_vec(q_meta: dict, df: pd.DataFrame) -> pd.Series:
    """Trả ``True`` cho mỗi respondent có câu trả lời khác null, khác rỗng cho câu *q_meta*.

    Dùng trong ``eval_condition_vec`` (``is_null``/``is_not_null``, ``ignore_no_data``)
    và trong ``QualityStep.run`` (phát hiện extraneous / routed_missing / missing).

    - Câu matrix (``Matrix_SA``/``Matrix_MA``/``Matrix_NUM``): ``True`` nếu BẤT KỲ cột
      sub-question nào có giá trị (không cần đủ mọi dòng); không tìm thấy cột
      sub-question thì dùng ``rawdata_columns`` của câu cha.
    - Câu MA: ``True`` nếu bất kỳ cột nhị phân (binary) nào khác null. Lưu ý: code
      hiện kiểm tra ``notna()`` chứ không kiểm tra giá trị == 1.
    - SA / ranking / NUM / sub-question: ``True`` nếu cột duy nhất có giá trị khác
      rỗng và khác chuỗi ``"nan"``.
    - Không tìm thấy cột nào trong ``df`` → mọi dòng ``False``.

    Parameters
    ----------
    q_meta : dict
        Metadata của câu hỏi (dùng ``answer_type``, ``rawdata_columns``, ``label``,
        ``sub_questions``).
    df : pandas.DataFrame
        Rawdata của các respondent cần kiểm tra.

    Returns
    -------
    pandas.Series
        Series bool cùng index với ``df``.
    """
    atype    = q_meta.get("answer_type", "")
    raw_cols: list[str] = q_meta.get("rawdata_columns") or [q_meta.get("label", "")]

    # ── Matrix (parent question): ANY sub-question row with data = answered ──
    if atype in _MATRIX_TYPES:
        sub_questions = q_meta.get("sub_questions", {})
        sub_cols: list[str] = []

        for sq in sub_questions.values():
            sq_cols  = sq.get("rawdata_columns") or [sq.get("label", "")]
            sq_atype = sq.get("answer_type", "SA")
            if sq_atype == "MA":
                from surveyflow.steps.table.banner_builder import _ma_col_map
                cm = _ma_col_map(sq_cols)
                sub_cols.extend(c for c in cm.values() if c in df.columns)
            else:
                sub_cols.extend(c for c in sq_cols if c in df.columns)

        if not sub_cols:
            # Fallback: use parent rawdata_columns (may list all sub-cols)
            sub_cols = [c for c in raw_cols if c in df.columns]

        if not sub_cols:
            return pd.Series(False, index=df.index)

        return df[sub_cols].notna().any(axis=1)

    # ── MA (binary columns) ────────────────────────────────────────────────
    if atype == "MA":
        from surveyflow.steps.table.banner_builder import _ma_col_map
        cm         = _ma_col_map(raw_cols)
        valid_cols = [c for c in cm.values() if c in df.columns]
        if not valid_cols:
            return pd.Series(False, index=df.index)
        return df[valid_cols].notna().any(axis=1)

    # ── SA / ranking / NUM / sub-question (single column) ─────────────────
    col = raw_cols[0] if raw_cols else ""
    if not col or col not in df.columns:
        return pd.Series(False, index=df.index)
    s = df[col]
    return s.notna() & (s.astype(str).str.strip().isin(["", "nan"]) == False)  # noqa: E712


# ── Private helpers ────────────────────────────────────────────────────────────

def _eval_select(
    codes: list[int],
    operator: str,
    atype: str,
    raw_cols: list[str],
    df: pd.DataFrame,
) -> pd.Series:
    """Đánh giá node lá có ``codes`` (so sánh mã lựa chọn của câu SA/MA).

    Được ``eval_condition_vec`` gọi khi node lá có key ``codes``.

    Parameters
    ----------
    codes : list[int]
        Danh sách mã lựa chọn trong điều kiện.
    operator : str
        Câu MA: ``"equal_and"`` (phải chọn TẤT CẢ các mã), ``"not_in"`` /
        ``"not_equal"`` (không chọn mã nào), operator khác (chọn ít nhất 1 mã).
        Câu SA/ranking/khác: ``"equal"`` / ``"not_equal"`` (so với ``codes[0]``),
        ``"in"`` / ``"not_in"``; operator khác → mọi dòng ``False``.
    atype : str
        ``answer_type`` của câu hỏi (``"MA"`` dùng cột nhị phân, còn lại dùng 1 cột).
    raw_cols : list[str]
        Các cột rawdata của câu hỏi.
    df : pandas.DataFrame
        Rawdata.

    Returns
    -------
    pandas.Series
        Series bool cùng index với ``df``; ``False`` hết nếu không có cột phù hợp.
    """
    if not raw_cols:
        return pd.Series(False, index=df.index)

    if atype == "MA":
        from surveyflow.steps.table.banner_builder import _ma_col_map
        cm = _ma_col_map(raw_cols)
        present_masks = [
            pd.to_numeric(df[cm[str(c)]], errors="coerce") == 1
            for c in codes if str(c) in cm and cm[str(c)] in df.columns
        ]
        if not present_masks:
            return pd.Series(False, index=df.index)

        if operator == "equal_and":
            # ALL codes must be selected simultaneously
            all_present = present_masks[0]
            for m in present_masks[1:]:
                all_present = all_present & m
            return all_present

        any_present = present_masks[0]
        for m in present_masks[1:]:
            any_present = any_present | m
        if operator in ("not_in", "not_equal"):
            return ~any_present
        return any_present

    # SA / ranking / etc.
    col = raw_cols[0]
    if col not in df.columns:
        return pd.Series(False, index=df.index)
    col_num = pd.to_numeric(df[col], errors="coerce")
    if not codes:
        return pd.Series(False, index=df.index)
    if operator == "equal":
        return col_num == codes[0]
    if operator == "not_equal":
        return col_num != codes[0]
    if operator == "in":
        return col_num.isin(codes)
    if operator == "not_in":
        return ~col_num.isin(codes)
    return pd.Series(False, index=df.index)


def _eval_numeric(
    value: Any,
    operator: str,
    raw_cols: list[str],
    df: pd.DataFrame,
) -> pd.Series:
    """Đánh giá node lá so sánh số: giá trị cột đầu tiên của câu hỏi so với ``value``.

    Được ``eval_condition_vec`` gọi khi node lá không có ``codes``,
    ``compare_question`` và không phải operator ``count_*``.

    Parameters
    ----------
    value : Any
        Ngưỡng so sánh (ép về ``float``); ``None`` → mọi dòng ``False``.
    operator : str
        ``"equal"``, ``"not_equal"``, ``"greater"``, ``"greater_or_equal"``,
        ``"less"``, ``"less_or_equal"``; operator khác → mọi dòng ``False``.
    raw_cols : list[str]
        Các cột rawdata của câu hỏi (chỉ dùng cột đầu tiên).
    df : pandas.DataFrame
        Rawdata.

    Returns
    -------
    pandas.Series
        Series bool cùng index với ``df``.
    """
    if not raw_cols or value is None:
        return pd.Series(False, index=df.index)
    col = raw_cols[0]
    if col not in df.columns:
        return pd.Series(False, index=df.index)
    col_num = pd.to_numeric(df[col], errors="coerce")
    v = float(value)
    mapping = {
        "equal":            col_num == v,
        "not_equal":        col_num != v,
        "greater":          col_num > v,
        "greater_or_equal": col_num >= v,
        "less":             col_num < v,
        "less_or_equal":    col_num <= v,
    }
    return mapping.get(operator, pd.Series(False, index=df.index))


def _eval_compare_question(
    ref_label: str,
    operator: str,
    raw_cols: list[str],
    df: pd.DataFrame,
    label_to_q: dict[str, dict],
) -> pd.Series:
    """So sánh giá trị (mã lựa chọn hoặc số) của 1 câu với giá trị của câu khác.

    Được ``eval_condition_vec`` gọi khi node lá có ``compare_question``. Chỉ so được
    câu 1 cột với câu 1 cột; dòng nào 1 trong 2 vế rỗng luôn ``False``.

    Parameters
    ----------
    ref_label : str
        Label của câu được so sánh tới (giá trị ``compare_question``).
    operator : str
        ``"equal"``, ``"not_equal"``, ``"greater"``, ``"greater_or_equal"``,
        ``"less"``, ``"less_or_equal"``; operator khác → mọi dòng ``False``.
    raw_cols : list[str]
        Các cột rawdata của câu bên trái (phải đúng 1 cột).
    df : pandas.DataFrame
        Rawdata.
    label_to_q : dict[str, dict]
        Map label → metadata câu hỏi, dùng để tìm cột của ``ref_label``.

    Returns
    -------
    pandas.Series
        Series bool cùng index với ``df``; ``False`` hết nếu không tìm được câu/cột
        hoặc một trong hai câu có nhiều hơn 1 cột.
    """
    ref_meta = label_to_q.get(ref_label)
    if ref_meta is None or not raw_cols:
        return pd.Series(False, index=df.index)
    ref_cols = ref_meta.get("rawdata_columns") or [ref_meta.get("label", ref_label)]
    if len(raw_cols) != 1 or len(ref_cols) != 1:
        return pd.Series(False, index=df.index)
    if raw_cols[0] not in df.columns or ref_cols[0] not in df.columns:
        return pd.Series(False, index=df.index)

    left  = pd.to_numeric(df[raw_cols[0]], errors="coerce")
    right = pd.to_numeric(df[ref_cols[0]], errors="coerce")
    both  = left.notna() & right.notna()
    mapping = {
        "equal":            left == right,
        "not_equal":        (left != right) & both,
        "greater":          left > right,
        "greater_or_equal": left >= right,
        "less":             left < right,
        "less_or_equal":    left <= right,
    }
    return mapping.get(operator, pd.Series(False, index=df.index))


def _eval_count(
    value: Any,
    operator: str,
    atype: str,
    raw_cols: list[str],
    df: pd.DataFrame,
) -> pd.Series:
    """Đánh giá operator ``count_*``: so số lựa chọn đã chọn (câu MA) với ngưỡng.

    Được ``eval_condition_vec`` gọi khi ``operator`` bắt đầu bằng ``"count_"``.
    Câu MA: đếm số cột nhị phân == 1 của mỗi respondent. Câu SA/NUM: coi như đếm
    0/1 (có giá trị số hay không).

    Parameters
    ----------
    value : Any
        Ngưỡng (ép về ``float``); ``None`` → mọi dòng ``False``.
    operator : str
        ``"count_equal"``, ``"count_not_equal"``, ``"count_less"``,
        ``"count_less_or_equal"``, ``"count_greater"``, ``"count_greater_or_equal"``;
        hậu tố khác → mọi dòng ``False``.
    atype : str
        ``answer_type`` của câu hỏi (``"MA"`` hoặc loại khác).
    raw_cols : list[str]
        Các cột rawdata của câu hỏi.
    df : pandas.DataFrame
        Rawdata.

    Returns
    -------
    pandas.Series
        Series bool cùng index với ``df``.
    """
    if value is None:
        return pd.Series(False, index=df.index)
    threshold = float(value)

    if atype == "MA":
        from surveyflow.steps.table.banner_builder import _ma_col_map
        cm         = _ma_col_map(raw_cols)
        valid_cols = [c for c in cm.values() if c in df.columns]
        if not valid_cols:
            return pd.Series(False, index=df.index)
        # Count number of binary cols == 1 per respondent
        count = (df[valid_cols].apply(pd.to_numeric, errors="coerce") == 1).sum(axis=1)
    else:
        # SA / NUM: treat as single-value count (0 or 1 based on has_answer)
        col = raw_cols[0] if raw_cols else ""
        if col not in df.columns:
            return pd.Series(False, index=df.index)
        count = pd.to_numeric(df[col], errors="coerce").notna().astype(int)

    op = operator.replace("count_", "")
    mapping = {
        "equal":            count == threshold,
        "not_equal":        count != threshold,
        "less":             count < threshold,
        "less_or_equal":    count <= threshold,
        "greater":          count > threshold,
        "greater_or_equal": count >= threshold,
    }
    return mapping.get(op, pd.Series(False, index=df.index))


def describe_condition(node: "dict | list") -> str:
    """Trả về chuỗi ngắn gọn, dễ đọc mô tả 1 condition node (dùng cho báo cáo quality).

    VD ``"S1 in [1, 2] AND (Q3 greater 5)"``. Node gộp nối các nhánh con bằng
    ``AND``/``OR`` (nhánh có dấu cách được bọc ngoặc); node lá có dạng
    ``"<question> <operator> <codes | value | compare_question>"``.

    Parameters
    ----------
    node : dict | list
        Condition node (gộp hoặc lá), hoặc list rule = AND ngầm định; rỗng → trả ``""``.

    Returns
    -------
    str
        Chuỗi mô tả điều kiện.
    """
    if not node:
        return ""
    if isinstance(node, list):
        # top-level list of rules = implicit AND (same as eval_condition_vec)
        parts = [describe_condition(r) for r in node]
        return " AND ".join(f"({p})" if " " in p else p for p in parts if p)
    if "condition" in node:
        op    = node["condition"]
        parts = [describe_condition(r) for r in (node.get("rules") or [])]
        return f" {op} ".join(f"({p})" if " " in p else p for p in parts)
    q  = node.get("question", "?")
    op = node.get("operator", "?")
    if "compare_question" in node:
        return f"{q} {op} {node['compare_question']}"
    if "codes" in node:
        return f"{q} {op} {node['codes']}"
    return f"{q} {op} {node.get('value')}"


def describe_trigger(
    node: "dict | list | None",
    df: pd.DataFrame,
    label_to_q: dict[str, dict],
) -> str:
    """Trả về chuỗi ngắn gọn chỉ mô tả các điều kiện con đang ``True`` với *df*.

    Thiết kế cho DataFrame 1 dòng (1 respondent). Duyệt cây điều kiện và chỉ giữ
    các nhánh OR/AND thực sự ``True``, giúp thấy rõ luật *nào* đã kích hoạt cho
    respondent đó. ``QualityStep.run`` gọi cho các vi phạm ``routed_missing`` và
    ``contradiction`` (ghi vào cột ``condition_trigger``).

    - List ở cấp cao nhất → coi như AND ngầm định, chỉ giữ các phần tử ``True``.
    - Node OR → chỉ giữ các nhánh con ``True``.
    - Node AND → giữ các nhánh con ``True`` (với AND đã ``True`` thì là tất cả).
    - Node lá → chuyển cho ``describe_condition`` (caller đã xác nhận nó ``True``).
    - Lỗi khi đánh giá 1 nhánh con → bỏ qua nhánh đó.

    Parameters
    ----------
    node : dict | list | None
        Condition node, list các node, hoặc ``None``/rỗng (→ trả ``""``).
    df : pandas.DataFrame
        Rawdata, thường chỉ 1 dòng (``df.loc[[idx]]``).
    label_to_q : dict[str, dict]
        Map label → metadata câu hỏi, từ ``build_label_to_q``.

    Returns
    -------
    str
        Chuỗi mô tả các nhánh đã kích hoạt; ``""`` nếu không có nhánh nào.
    """
    if not node:
        return ""

    if isinstance(node, list):
        # Top-level list of rules treated as implicit AND
        parts: list[str] = []
        for r in node:
            try:
                if eval_condition_vec(r, df, label_to_q).all():
                    part = describe_trigger(r, df, label_to_q)
                    if part:
                        parts.append(part)
            except Exception:
                pass
        return " AND ".join(f"({p})" if " " in p else p for p in parts)

    if "condition" in node:
        logic = node["condition"].upper()
        rules = node.get("rules") or []
        parts = []
        for r in rules:
            try:
                if eval_condition_vec(r, df, label_to_q).all():
                    part = describe_trigger(r, df, label_to_q)
                    if part:
                        parts.append(part)
            except Exception:
                pass
        if not parts:
            return ""
        sep = f" {logic} "
        return sep.join(f"({p})" if " " in p else p for p in parts)

    # Leaf node — always included by caller (they already verified it's True)
    return describe_condition(node)
