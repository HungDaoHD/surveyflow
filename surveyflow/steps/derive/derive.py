"""Biến phái sinh (derived variables) — file ``data/derived.json``.

Vai trò
-------
Tạo biến mới từ rawdata **lúc chạy**, mỗi lần pipeline chạy bước table:
``rawdata.csv`` / ``metadata.json`` trên đĩa **không bao giờ bị sửa**, nên khi
ingest lại data từ QMe thì biến phái sinh không bị mất hay lệch. Kết quả là 1
DataFrame + metadata trong bộ nhớ, trong đó mỗi biến phái sinh trông giống hệt 1
câu hỏi thật (``label``, ``answer_type``, ``choices_i18n``, ``rawdata_columns``,
``position``), nên mọi tính năng của bảng (banner, stub, filter, weight, sig)
đều dùng được trên nó.

Ai gọi: ``Pipeline._apply_derived`` (pipeline.py) gọi ``load_ft_coded`` (thêm
câu FT đã code) rồi ``load_derived_config`` + ``apply_derived``, trước các bước
analysis / export / table — cả 3 bước đều dùng chung data đã phái sinh.

Cấu trúc ``derived.json``
-------------------------
Là 1 **list** định nghĩa (hoặc dict ``{"variables": [...]}``), áp dụng **theo
thứ tự** — định nghĩa sau được dùng biến của định nghĩa trước. Field chung của
mỗi định nghĩa:

- ``name`` (bắt buộc): tên biến, bắt đầu bằng chữ cái, chỉ gồm chữ/số/``_``;
  không được trùng câu/cột đã có.
- ``op`` (bắt buộc): 1 trong các phép dưới đây.
- ``title`` (tuỳ chọn): chuỗi hoặc ``{"vi": .., "en": ..}`` — làm
  ``question_i18n`` + ``title_i18n``; bỏ trống thì dùng ``name``.
- ``base`` (tuỳ chọn): filter giới hạn respondent được tính (ngoài base = trống).
- ``scale_class`` (tuỳ chọn): ghi thẳng vào metadata (VD ``"Ordinal"``).

Các phép (``"op"``):

recode         SA hoặc MA từ điều kiện. ``answer_type``: ``"SA"`` (mặc định)
               hoặc ``"MA"``; ``choices``: [{code, label, filter}], filter
               theo cú pháp filter của datatable.json (``and``/``or``/
               ``question``+``codes``+``op``) cộng thêm ``"range": [lo, hi]``
               (số, gồm 2 đầu, ``null`` = mở) và ``"not"``. SA: choice khớp
               đầu tiên thắng; ``else`` = {code, label} cho người trong base
               không khớp choice nào. MA: mỗi choice 1 cột ``<name>_<code>``.
compute        NUM từ biểu thức số học trên cột/câu: ``expr`` (tham chiếu
               trong ``[...]``, + - * /, ngoặc, ``sum/mean/min/max(...)``;
               chia cho 0 → trống), ``fillna`` (giá trị thay cho trống trước
               khi tính), ``round`` (số chữ số thập phân).
count_ma       NUM = số code đã chọn trong 1 câu MA: ``question``, ``codes``
               (tuỳ chọn, mặc định mọi code).
combine        MA = hợp (union) của nhiều câu SA/MA: ``sources`` (list câu),
               ``choices`` (tuỳ chọn, chọn/đổi nhãn code).
ranking_score  multiplenumber = điểm theo từng item của 1 câu ranking:
               ``question``, ``scores`` ``{vị trí: điểm}`` (mặc định hạng 1 =
               N điểm, ..., hạng N = 1 điểm).
rim_weight     NUM = trọng số rim (raking): ``targets`` [{question, targets
               {code: tỷ lệ}}], ``cap`` [lo, hi], ``max_iter`` (100),
               ``tolerance`` (1e-4).
kmeans         SA "Cluster 1..k" từ k-means: ``x`` (list cột/câu số), ``k``
               (số hoặc ``"auto"``), ``max_k`` (8), ``scale`` (``"zscore"``),
               ``seed`` (42), ``fillna``.
stack          Không thêm biến vào data chính — tạo 1 **dataset riêng** 1 dòng
               mỗi respondent × item (product test, nhiều brand): ``id``
               {name, title}, ``items`` [{code, label, filter}], ``variables``
               [{name, title, sources: 1 câu mỗi item}], ``keep`` (câu giữ
               nguyên). Table item chọn dataset bằng ``"dataset": "<name>"``.

Ví dụ::

    [
      {"name": "AGE_GRP", "op": "recode", "title": "Nhóm tuổi",
       "choices": [
         {"code": 1, "label": "18-24", "filter": {"question": "S2", "range": [18, 24]}},
         {"code": 2, "label": "25+",   "filter": {"question": "S2", "range": [25, null]}}]},
      {"name": "TOTAL_SPEND", "op": "compute", "expr": "[Q5_1] + [Q5_2]", "fillna": 0},
      {"name": "N_BRANDS", "op": "count_ma", "question": "Q3"}
    ]

Xem CLAUDE.md (mục "Biến phái sinh — derived.json") để có schema đầy đủ.
"""
from __future__ import annotations

import ast
import json
import logging
import re
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from surveyflow.steps.table.banner_builder import _ma_col_map, eval_filter

logger = logging.getLogger(__name__)

DERIVED_FILE = "derived.json"
OPS = ("recode", "compute", "count_ma", "combine", "ranking_score", "rim_weight", "stack",
       "kmeans")
_NAME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*$")
_REF_RE = re.compile(r"\[([^\[\]]+)\]")


class DerivedConfigError(ValueError):
    """Lỗi định nghĩa trong derived.json không hợp lệ.

    Được raise bởi mọi hàm trong module khi 1 định nghĩa sai (thiếu field, tên
    trùng, câu không tồn tại, sai loại câu...). Thông báo lỗi luôn bắt đầu bằng
    vị trí, VD ``"derived.json #3 (AGE_GRP): ..."``. Là subclass của
    ``ValueError``.
    """


# ── loading ───────────────────────────────────────────────────────────────────

def load_derived_config(source: "str | Path | list | None") -> list[dict]:
    """Đọc cấu hình derived.json thành list định nghĩa biến.

    Gọi bởi ``Pipeline._apply_derived`` trước ``apply_derived``.

    Parameters
    ----------
    source : str | Path | list | None
        Đường dẫn tới file derived.json, hoặc list định nghĩa đã có sẵn (trả
        về nguyên), hoặc ``None`` (không có biến phái sinh → ``[]``). File có
        thể là list, hoặc dict dạng ``{"variables": [...]}``.

    Returns
    -------
    list[dict]
        Danh sách định nghĩa biến, giữ nguyên thứ tự.

    Raises
    ------
    DerivedConfigError
        Khi nội dung file không phải list (sau khi lấy ``"variables"``).
    """
    if source is None:
        return []
    if isinstance(source, list):
        return source
    path = Path(source)
    with path.open(encoding="utf-8") as f:
        cfg = json.load(f)
    if isinstance(cfg, dict):
        cfg = cfg.get("variables", [])
    if not isinstance(cfg, list):
        raise DerivedConfigError(f"{path}: expected a list of variable definitions")
    return cfg


# ── helpers ───────────────────────────────────────────────────────────────────

def _i18n(v: Any) -> dict:
    """Chuẩn hoá 1 nhãn thành dict i18n ``{"vi": .., "en": ..}``.

    Parameters
    ----------
    v : Any
        ``None`` → ``{}``; dict → giữ key, ép giá trị sang str; giá trị khác
        (chuỗi, số) → dùng cùng chuỗi cho cả ``vi`` lẫn ``en``.

    Returns
    -------
    dict
        Nhãn dạng i18n.
    """
    if v is None:
        return {}
    if isinstance(v, dict):
        return {k: str(x) for k, x in v.items()}
    return {"vi": str(v), "en": str(v)}


def _lookup(metadata: dict) -> "tuple[dict, dict]":
    """Dựng bảng tra cứu câu hỏi theo label (dùng lại ``_build_lookup_maps`` của table step).

    Parameters
    ----------
    metadata : dict
        Metadata đầy đủ (có key ``"questions"``).

    Returns
    -------
    tuple[dict, dict]
        ``(col_map, q_meta)`` — đúng định dạng mà ``eval_filter`` cần.
    """
    from surveyflow.steps.table.table_step import _build_lookup_maps
    return _build_lookup_maps(metadata)


class _Ctx:
    """Ngữ cảnh đang dựng: df + metadata, kèm bảng tra label luôn được cập nhật.

    ``apply_derived`` tạo 1 ``_Ctx`` rồi truyền cho mọi hàm ``_op_*`` /
    ``_build_stack``; sau mỗi biến mới thì gọi ``refresh()`` để biến đó tra
    cứu được ở định nghĩa sau.
    """

    def __init__(self, df: pd.DataFrame, metadata: dict):
        """Khởi tạo ngữ cảnh và dựng bảng tra cứu.

        Parameters
        ----------
        df : pd.DataFrame
            Rawdata (bản copy, sẽ được nối thêm cột phái sinh).
        metadata : dict
            Metadata (bản deep copy, sẽ được thêm câu phái sinh).
        """
        self.df = df
        self.metadata = metadata
        self.refresh()

    def refresh(self) -> None:
        """Dựng lại ``col_map`` / ``q_meta`` từ ``self.metadata`` (gọi sau khi thêm câu mới)."""
        self.col_map, self.q_meta = _lookup(self.metadata)

    def meta(self, q: str, where: str) -> dict:
        """Lấy metadata của 1 câu theo label.

        Parameters
        ----------
        q : str
            Label câu hỏi (VD ``"Q5"``).
        where : str
            Nhãn vị trí dùng trong thông báo lỗi, VD "derived.json #3 (AGE_GRP)".

        Returns
        -------
        dict
            Entry metadata của câu đó.

        Raises
        ------
        DerivedConfigError
            Khi không có câu nào mang label ``q``.
        """
        m = self.q_meta.get(q)
        if not m:
            raise DerivedConfigError(f"{where}: question '{q}' not found in metadata")
        return m

    def mask(self, flt: "dict | None") -> pd.Series:
        """Tính mask respondent (bool) cho 1 filter.

        Parameters
        ----------
        flt : dict | None
            Filter theo cú pháp ``eval_filter`` (``and``/``or``/``not``/
            ``question``+``codes``/``range``). ``None``/``{}`` → toàn True.

        Returns
        -------
        pd.Series
            Series bool cùng index với ``self.df``; giá trị NA được coi là False.
        """
        return eval_filter(self.df, flt, self.q_meta, self.col_map).fillna(False).astype(bool)

    def numeric(self, ref: str, where: str) -> pd.Series:
        """Lấy 1 cột số theo tên cột df hoặc label câu hỏi chỉ có 1 cột.

        Tên cột trong df được ưu tiên trước label câu hỏi. Giá trị không phải
        số → NaN.

        Parameters
        ----------
        ref : str
            Tên cột trong rawdata (VD ``"Q5_1"``) hoặc label câu 1 cột (SA,
            NUM...).
        where : str
            Nhãn vị trí dùng trong thông báo lỗi.

        Returns
        -------
        pd.Series
            Cột dạng float.

        Raises
        ------
        DerivedConfigError
            Khi ``ref`` là câu MA/Matrix_SA/Matrix_MA/multiplenumber/ranking
            hoặc có ≠ 1 cột (phải tham chiếu 1 cột cụ thể hoặc dùng
            count_ma), hoặc khi không tìm thấy cột/câu nào tên ``ref``.
        """
        if ref in self.df.columns:
            return pd.to_numeric(self.df[ref], errors="coerce")
        m = self.q_meta.get(ref)
        if m:
            cols = m.get("rawdata_columns") or []
            if m.get("answer_type") in ("MA", "Matrix_SA", "Matrix_MA", "multiplenumber", "ranking") \
                    or len(cols) != 1:
                raise DerivedConfigError(
                    f"{where}: '{ref}' is {m.get('answer_type')} with {len(cols)} columns — "
                    f"refer to one column (e.g. '{cols[0] if cols else ref}') or use count_ma")
            if cols[0] in self.df.columns:
                return pd.to_numeric(self.df[cols[0]], errors="coerce")
        raise DerivedConfigError(f"{where}: no column or question named '{ref}'")

    def answered_codes(self, q: str, where: str) -> "tuple[pd.Series, dict[str, pd.Series]]":
        """Trả về (mask đã trả lời, {code: mask đã chọn}) cho 1 câu SA hoặc MA.

        Dùng bởi ``count_ma`` và ``combine``. MA: "đã trả lời" = có ít nhất 1
        cột nhị phân không trống, "đã chọn" = cột code đó == 1. SA: "đã trả
        lời" = cột không trống, "đã chọn" = giá trị == code (code lấy từ
        ``choices_i18n``).

        Parameters
        ----------
        q : str
            Label câu SA hoặc MA.
        where : str
            Nhãn vị trí dùng trong thông báo lỗi.

        Returns
        -------
        tuple[pd.Series, dict[str, pd.Series]]
            ``(answered, {code (str): chosen})``, đều là Series bool.

        Raises
        ------
        DerivedConfigError
            Khi câu không tồn tại, câu MA không có cột nhị phân nào trong
            rawdata, hoặc câu không phải SA/MA.
        """
        m = self.meta(q, where)
        atype = m.get("answer_type")
        codes = sorted((m.get("choices_i18n") or {}).keys(), key=lambda c: float(c))
        if atype == "MA":
            cmap = {c: col for c, col in _ma_col_map(m.get("rawdata_columns", [])).items()
                    if col in self.df.columns}
            if not cmap:
                raise DerivedConfigError(f"{where}: MA '{q}' has no binary columns in rawdata")
            frame = self.df[list(cmap.values())].apply(pd.to_numeric, errors="coerce")
            answered = frame.notna().any(axis=1)
            chosen = {c: pd.to_numeric(self.df[col], errors="coerce").fillna(0) == 1
                      for c, col in cmap.items()}
            return answered, chosen
        if atype == "SA":
            x = self.numeric(q, where)
            return x.notna(), {c: x == float(c) for c in codes}
        raise DerivedConfigError(f"{where}: '{q}' is {atype}; only SA or MA can be used here")


# ── vectorised safe expression (compute) ──────────────────────────────────────

_FUNCS = {"sum", "mean", "min", "max"}


def _eval_expr(expr: str, ctx: _Ctx, where: str, fillna: "float | None") -> pd.Series:
    """Tính an toàn (vector hoá) 1 biểu thức số học của phép ``compute``.

    Mỗi tham chiếu ``[...]`` được thay bằng 1 biến tạm ``__rN`` trỏ tới cột số
    (qua ``_Ctx.numeric``), rồi biểu thức được parse bằng ``ast`` và chỉ cho
    phép: số, tham chiếu, ``+ - * /``, dấu +/- đơn, ngoặc, và hàm
    ``sum/mean/min/max(...)`` theo từng dòng (``sum`` của toàn trống = trống).
    Chia cho 0 → NaN. Không dùng ``eval`` nên không chạy được code tuỳ ý.

    Parameters
    ----------
    expr : str
        Biểu thức, VD ``"([Q5_1] + [Q5_2]) / 2"`` hoặc ``"sum([A],[B],[C])"``.
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.
    fillna : float | None
        Giá trị thay cho ô trống của mỗi tham chiếu trước khi tính; ``None`` =
        giữ trống (kết quả trống nếu thiếu toán hạng).

    Returns
    -------
    pd.Series
        Kết quả float cho mỗi respondent.

    Raises
    ------
    DerivedConfigError
        Khi biểu thức sai cú pháp, dùng thành phần không được phép, hoặc
        tham chiếu không hợp lệ.
    """
    refs: dict[str, pd.Series] = {}

    def _sub(m: re.Match) -> str:
        """Thay 1 tham chiếu ``[ref]`` (match ``m``) bằng tên biến tạm và lưu cột số tương ứng."""
        name = f"__r{len(refs)}"
        s = ctx.numeric(m.group(1).strip(), where)
        refs[name] = s.fillna(fillna) if fillna is not None else s
        return name

    src = _REF_RE.sub(_sub, expr)
    try:
        tree = ast.parse(src, mode="eval")
    except SyntaxError as e:
        raise DerivedConfigError(f"{where}: invalid expression '{expr}': {e.msg}") from None
    idx = ctx.df.index

    def ev(node):
        """Đánh giá đệ quy 1 nút AST ``node`` thành Series; nút không được phép → DerivedConfigError."""
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) \
                and not isinstance(node.value, bool):
            return pd.Series(float(node.value), index=idx)
        if isinstance(node, ast.Name) and node.id in refs:
            return refs[node.id].astype(float)
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.USub, ast.UAdd)):
            v = ev(node.operand)
            return -v if isinstance(node.op, ast.USub) else v
        if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            a, b = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Add):
                return a + b
            if isinstance(node.op, ast.Sub):
                return a - b
            if isinstance(node.op, ast.Mult):
                return a * b
            return a / b.where(b != 0)              # x / 0 → NaN
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) \
                and node.func.id in _FUNCS and node.args and not node.keywords:
            frame = pd.concat([ev(a) for a in node.args], axis=1)
            f = node.func.id
            if f == "sum":
                return frame.sum(axis=1, min_count=1)
            return getattr(frame, f)(axis=1)
        raise DerivedConfigError(
            f"{where}: '{expr}' — only numbers, [refs], + - * /, parentheses and "
            f"sum/mean/min/max(...) are allowed")

    return ev(tree)


# ── operations: each returns (columns: {col: Series}, meta: dict) ─────────────

def _choices_list(d: dict, where: str) -> list[dict]:
    """Lấy và kiểm tra field ``choices`` của 1 định nghĩa.

    Parameters
    ----------
    d : dict
        Một định nghĩa biến trong derived.json.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    list[dict]
        List choice (mỗi phần tử có ``code``).

    Raises
    ------
    DerivedConfigError
        Khi ``choices`` không phải list không rỗng, hoặc 1 choice thiếu ``code``.
    """
    ch = d.get("choices")
    if not isinstance(ch, list) or not ch:
        raise DerivedConfigError(f"{where}: 'choices' must be a non-empty list")
    for c in ch:
        if "code" not in c:
            raise DerivedConfigError(f"{where}: every choice needs a 'code'")
    return ch


def _op_recode(d: dict, ctx: _Ctx, where: str):
    """Phép ``recode``: tạo câu SA hoặc MA từ điều kiện filter.

    SA: 1 cột ``<name>``; với mỗi respondent trong ``base``, choice **đầu
    tiên** có filter khớp thắng; nếu có ``else`` ({code, label}) thì người
    trong base không khớp choice nào nhận code đó; còn lại để trống. MA: mỗi
    choice 1 cột ``<name>_<code>`` = 1/0 cho người trong base (ngoài base =
    trống), không loại trừ lẫn nhau.

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name``, ``answer_type`` (``"SA"`` mặc định | ``"MA"``),
        ``choices`` [{code, label, filter}], ``else`` (tuỳ chọn, chỉ SA),
        ``base`` (filter, tuỳ chọn).
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi, VD "derived.json #3 (AGE_GRP)".

    Returns
    -------
    tuple[dict, dict]
        ({tên cột: Series}, metadata của câu mới: answer_type, choices_i18n,
        rawdata_columns).

    Raises
    ------
    DerivedConfigError
        Khi ``answer_type`` không phải SA/MA hoặc ``choices`` không hợp lệ.
    """
    name = d["name"]
    atype = d.get("answer_type", "SA")
    if atype not in ("SA", "MA"):
        raise DerivedConfigError(f"{where}: recode answer_type must be 'SA' or 'MA'")
    choices = _choices_list(d, where)
    base = ctx.mask(d.get("base"))
    choice_meta = {str(c["code"]): _i18n(c.get("label", c["code"])) for c in choices}

    if atype == "SA":
        out = pd.Series(np.nan, index=ctx.df.index)
        for c in choices:                                   # first match wins
            hit = base & out.isna() & ctx.mask(c.get("filter"))
            out[hit] = float(c["code"])
        if d.get("else") is not None:
            e = d["else"]
            out[base & out.isna()] = float(e["code"])
            choice_meta[str(e["code"])] = _i18n(e.get("label", e["code"]))
        return {name: out}, {"answer_type": "SA", "choices_i18n": choice_meta,
                             "rawdata_columns": [name]}

    cols = {}
    for c in choices:
        col = f"{name}_{c['code']}"
        cols[col] = ctx.mask(c.get("filter")).astype(float).where(base)
    return cols, {"answer_type": "MA", "choices_i18n": choice_meta,
                  "rawdata_columns": list(cols)}


def _op_compute(d: dict, ctx: _Ctx, where: str):
    """Phép ``compute``: tạo câu NUM từ 1 biểu thức số học.

    Kết quả ±inf → trống; làm tròn nếu có ``round``; người ngoài ``base`` →
    trống. Xem ``_eval_expr`` cho cú pháp biểu thức.

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name``, ``expr`` (bắt buộc), ``fillna`` (số, tuỳ chọn),
        ``round`` (số nguyên, tuỳ chọn), ``base`` (filter, tuỳ chọn).
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[dict, dict]
        ({name: Series}, metadata câu NUM mới).

    Raises
    ------
    DerivedConfigError
        Khi thiếu ``expr`` hoặc biểu thức không hợp lệ.
    """
    if "expr" not in d:
        raise DerivedConfigError(f"{where}: compute needs 'expr'")
    out = _eval_expr(str(d["expr"]), ctx, where, d.get("fillna"))
    out = out.replace([np.inf, -np.inf], np.nan)
    if d.get("round") is not None:
        out = out.round(int(d["round"]))
    out = out.where(ctx.mask(d.get("base")))
    return {d["name"]: out}, {"answer_type": "NUM", "choices_i18n": {},
                              "rawdata_columns": [d["name"]]}


def _op_count_ma(d: dict, ctx: _Ctx, where: str):
    """Phép ``count_ma``: câu NUM = số code đã chọn trong 1 câu MA.

    Chỉ tính cho người đã trả lời câu MA và nằm trong ``base``; còn lại trống.

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name``, ``question`` (label câu MA), ``codes`` (list
        code cần đếm, tuỳ chọn — mặc định mọi code), ``base`` (tuỳ chọn).
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[dict, dict]
        ({name: Series}, metadata câu NUM mới).

    Raises
    ------
    DerivedConfigError
        Khi câu không tồn tại / không phải MA, hoặc ``codes`` có code không
        thuộc câu đó.
    """
    q = d.get("question") or ""
    answered, chosen = ctx.answered_codes(q, where)
    if ctx.meta(q, where).get("answer_type") != "MA":
        raise DerivedConfigError(f"{where}: count_ma needs an MA question, '{q}' is not")
    codes = [str(c) for c in d["codes"]] if d.get("codes") else list(chosen)
    missing = [c for c in codes if c not in chosen]
    if missing:
        raise DerivedConfigError(f"{where}: codes {missing} not in '{q}'")
    cnt = sum((chosen[c].astype(float) for c in codes), pd.Series(0.0, index=ctx.df.index))
    out = cnt.where(answered & ctx.mask(d.get("base")))
    return {d["name"]: out}, {"answer_type": "NUM", "choices_i18n": {},
                              "rawdata_columns": [d["name"]]}


def _op_combine(d: dict, ctx: _Ctx, where: str):
    """Phép ``combine``: câu MA = hợp (union) của nhiều câu SA/MA.

    Code ``c`` được chọn nếu respondent chọn ``c`` ở **bất kỳ** câu nguồn nào.
    Base = đã trả lời ít nhất 1 câu nguồn và nằm trong ``base``. Nhãn code lấy
    từ câu nguồn đầu tiên có code đó (hoặc ``label`` trong ``choices``).

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name``, ``sources`` (list label câu SA/MA), ``choices``
        (tuỳ chọn, [{code, label}] — chỉ giữ các code này theo đúng thứ tự,
        đổi nhãn nếu có ``label``; mặc định mọi code, sắp tăng dần), ``base``.
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[dict, dict]
        ({``<name>_<code>``: Series 1/0/trống}, metadata câu MA mới).

    Raises
    ------
    DerivedConfigError
        Khi thiếu ``sources``, câu nguồn không phải SA/MA, hoặc ``choices`` có
        code không tồn tại trong các câu nguồn.
    """
    sources = d.get("sources") or []
    if len(sources) < 1:
        raise DerivedConfigError(f"{where}: combine needs 'sources' (list of SA/MA questions)")
    answered = pd.Series(False, index=ctx.df.index)
    chosen_by_code: dict[str, pd.Series] = {}
    labels: dict[str, dict] = {}
    for q in sources:
        ans, chosen = ctx.answered_codes(q, where)
        answered |= ans
        ci = ctx.meta(q, where).get("choices_i18n") or {}
        for c, m in chosen.items():
            chosen_by_code[c] = chosen_by_code.get(c, pd.Series(False, index=ctx.df.index)) | m
            labels.setdefault(c, ci.get(c) or {"vi": c, "en": c})
    if d.get("choices"):
        sel = {str(c["code"]): c for c in d["choices"]}
        missing = [c for c in sel if c not in chosen_by_code]
        if missing:
            raise DerivedConfigError(f"{where}: codes {missing} not found in {sources}")
        codes = list(sel)
        for c, e in sel.items():
            if e.get("label") is not None:
                labels[c] = _i18n(e["label"])
    else:
        codes = sorted(chosen_by_code, key=float)
    base = answered & ctx.mask(d.get("base"))
    name = d["name"]
    cols = {f"{name}_{c}": chosen_by_code[c].astype(float).where(base) for c in codes}
    return cols, {"answer_type": "MA", "choices_i18n": {c: labels[c] for c in codes},
                  "rawdata_columns": list(cols)}


def _op_ranking_score(d: dict, ctx: _Ctx, where: str):
    """Phép ``ranking_score``: câu multiplenumber = điểm của từng item trong 1 câu ranking.

    Mỗi item (code trong ``choices_i18n``) có 1 cột ``<name>_n<code>`` = điểm
    của vị trí mà respondent xếp item đó (lấy vị trí có điểm đầu tiên). Người
    trong base nhưng không xếp item đó (hoặc xếp ở vị trí không có điểm) để
    trống: trong bảng, "percent" của multiplenumber = % người xếp item ở 1 vị
    trí có điểm, còn "mean" (base chung, thiếu = 0) = điểm trung bình trên base.

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name``, ``question`` (label câu ranking), ``scores``
        (tuỳ chọn, ``{vị trí: điểm}`` với vị trí 1..N; mặc định hạng 1 = N
        điểm, ..., hạng N = 1 điểm, N = số cột rank), ``base``.
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[dict, dict]
        ({``<name>_n<code>``: Series}, metadata câu multiplenumber mới).

    Raises
    ------
    DerivedConfigError
        Khi câu không phải ranking, không có cột rank trong rawdata, hoặc
        ``scores`` có vị trí ngoài 1..N.
    """
    q = d.get("question") or ""
    m = ctx.meta(q, where)
    if m.get("answer_type") != "ranking":
        raise DerivedConfigError(f"{where}: ranking_score needs a ranking question, '{q}' is not")
    rank_cols = [c for c in m.get("rawdata_columns", []) if c in ctx.df.columns]
    if not rank_cols:
        raise DerivedConfigError(f"{where}: ranking '{q}' has no columns in rawdata")
    n = len(rank_cols)
    scores = d.get("scores") or {str(p): n - p + 1 for p in range(1, n + 1)}
    scores = {int(k): float(v) for k, v in scores.items()}
    if any(p < 1 or p > n for p in scores):
        raise DerivedConfigError(f"{where}: scores positions must be 1..{n}")
    ranks = [pd.to_numeric(ctx.df[c], errors="coerce") for c in rank_cols]
    base = pd.concat(ranks, axis=1).notna().any(axis=1) & ctx.mask(d.get("base"))
    name = d["name"]
    ci = m.get("choices_i18n") or {}
    cols = {}
    for code in sorted(ci, key=float):
        s = pd.Series(np.nan, index=ctx.df.index)
        for pos, r in enumerate(ranks, 1):
            if pos in scores:
                s[(r == float(code)) & s.isna()] = scores[pos]
        cols[f"{name}_n{code}"] = s.where(base)
    # respondents in base who did not rank an item stay NaN for it: the table's
    # multiplenumber "percent" = % who ranked it in a scored position, and
    # "mean" (common base, missing = 0) = average score over the base
    return cols, {"answer_type": "multiplenumber", "choices_i18n": dict(ci),
                  "rawdata_columns": list(cols)}


def _op_rim_weight(d: dict, ctx: _Ctx, where: str):
    """Phép ``rim_weight``: trọng số rim (raking / iterative proportional fitting).

    ``targets``: [{"question": Q, "targets": {code: tỷ lệ}}] — tỷ lệ tính
    theo % hoặc theo phần (mỗi chiều được chuẩn hoá về tổng = 1). Respondent
    trong ``base`` nhận trọng số (trung bình = 1 trên base, ngoài base =
    trống); respondent không trả lời 1 chiều thì đơn giản không được điều
    chỉnh trên chiều đó. ``cap: [lo, hi]`` cắt trọng số (tương đối so với
    trung bình 1) sau mỗi vòng lặp; cuối cùng lặp clip + chuẩn hoá lại để
    vừa giữ cap vừa giữ trung bình 1.

    Mỗi vòng: với từng chiều, nhân trọng số của nhóm code ``c`` với
    ``share[c] * tổng / tổng_nhóm[c]``. Dừng khi chênh lệch lớn nhất giữa tỷ
    lệ đạt được và mục tiêu < ``tolerance``. Không hội tụ → chỉ ghi warning.
    Log hiệu suất ``efficiency = (Σw)² / (n · Σw²)``.

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name``, ``targets`` (bắt buộc), ``base`` (tuỳ chọn),
        ``max_iter`` (int, mặc định 100), ``tolerance`` (float, mặc định
        1e-4), ``cap`` (``[lo, hi]`` với 0 ≤ lo ≤ 1 ≤ hi, tuỳ chọn).
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[dict, dict]
        ({name: Series trọng số}, metadata câu NUM mới, kèm ``weight_info``
        {iterations, converged, efficiency, min, max}).

    Raises
    ------
    DerivedConfigError
        Khi thiếu ``targets``, base rỗng, ``cap`` sai, tỷ lệ âm / toàn 0, có
        code trong data mà không có target, code có target > 0 mà không có
        respondent, hoặc code có respondent mà target = 0.
    """
    dims = d.get("targets") or []
    if not dims:
        raise DerivedConfigError(f"{where}: rim_weight needs 'targets'")
    base = ctx.mask(d.get("base"))
    if not base.any():
        raise DerivedConfigError(f"{where}: base is empty")
    max_iter = int(d.get("max_iter", 100))
    if max_iter < 1:
        raise DerivedConfigError(f"{where}: max_iter must be ≥ 1")
    tol = float(d.get("tolerance", 1e-4))
    cap = d.get("cap")
    lo_cap, hi_cap = (float(cap[0]), float(cap[1])) if cap else (None, None)
    if cap and not (0 <= lo_cap <= 1 <= hi_cap):
        raise DerivedConfigError(f"{where}: cap must be [lo, hi] with lo ≤ 1 ≤ hi")

    prepared = []
    for k, dim in enumerate(dims, 1):
        q = dim.get("question") or ""
        tg = dim.get("targets") or {}
        x = ctx.numeric(q, f"{where} targets #{k}")[base]
        shares = {float(c): float(v) for c, v in tg.items()}
        tot = sum(shares.values())
        if tot <= 0 or any(v < 0 for v in shares.values()):
            raise DerivedConfigError(f"{where}: targets of '{q}' must be ≥ 0 and not all 0")
        shares = {c: v / tot for c, v in shares.items()}
        present = set(x.dropna().unique())
        extra = sorted(present - set(shares))
        if extra:
            raise DerivedConfigError(
                f"{where}: '{q}' has code(s) {[int(c) if c.is_integer() else c for c in extra]} "
                f"in the data but no target — add them (target 0 is not allowed for "
                f"existing respondents) or exclude them with 'base'")
        empty = [c for c, v in shares.items() if v > 0 and c not in present]
        if empty:
            raise DerivedConfigError(
                f"{where}: '{q}' target code(s) {empty} have no respondent in the base")
        zero = [c for c, v in shares.items() if v == 0 and c in present]
        if zero:
            raise DerivedConfigError(f"{where}: '{q}' code(s) {zero} have respondents but target 0")
        prepared.append((q, x, shares))

    w = pd.Series(1.0, index=base[base].index)
    n = len(w)
    converged = False
    for it in range(1, max_iter + 1):
        for q, x, shares in prepared:
            ok = x.notna()
            tot = w[ok].sum()
            sums = w[ok].groupby(x[ok]).sum()
            factor = pd.Series({c: shares[c] * tot / sums[c] for c in sums.index})
            w[ok] = w[ok] * x[ok].map(factor)
        if lo_cap is not None:
            w = w * (n / w.sum())
            w = w.clip(lo_cap, hi_cap)
        gap = 0.0
        for q, x, shares in prepared:
            ok = x.notna()
            got = w[ok].groupby(x[ok]).sum() / w[ok].sum()
            gap = max(gap, max(abs(got.get(c, 0.0) - s) for c, s in shares.items()))
        if gap < tol:
            converged = True
            break
    w = w * (n / w.sum())
    if lo_cap is not None:                     # keep the cap AND mean 1
        for _ in range(100):
            w = w.clip(lo_cap, hi_cap)
            w = w * (n / w.sum())
            if w.max() <= hi_cap + 1e-9 and w.min() >= lo_cap - 1e-9:
                break
    if not converged:
        logger.warning("%s: rim weighting did not converge in %d iterations (max gap %.4f)%s",
                       where, max_iter, gap, " — cap may be too tight" if cap else "")
    eff = float(w.sum() ** 2 / (n * (w ** 2).sum()))
    logger.info("%s: rim weights n=%d, %d iteration(s), min %.3f / max %.3f, "
                "efficiency %.1f%%", where, n, it, w.min(), w.max(), eff * 100)
    out = pd.Series(np.nan, index=ctx.df.index)
    out[w.index] = w
    return {d["name"]: out}, {"answer_type": "NUM", "choices_i18n": {},
                              "rawdata_columns": [d["name"]],
                              "weight_info": {"iterations": it, "converged": converged,
                                              "efficiency": round(eff, 4),
                                              "min": round(float(w.min()), 4),
                                              "max": round(float(w.max()), 4)}}


def _op_kmeans(d: dict, ctx: _Ctx, where: str):
    """Phép ``kmeans``: biến phân khúc (SA "Cluster 1..k") từ k-means trên cột/câu số.

    Dùng cùng thuật toán với phân tích "kmeans" (``analysis/methods.py``), nên
    sheet phân tích sẽ mô tả đúng các phân khúc này khi dùng cùng x/k/seed.
    Chỉ respondent trong ``base`` có đủ mọi giá trị (sau ``fillna``) mới được
    gán cluster; còn lại trống. Câu MA/multiplenumber trong ``x`` được mở
    thành các cột theo code.

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name``, ``x`` (list tên cột hoặc label câu, bắt buộc),
        ``k`` (int hoặc ``"auto"`` mặc định — chọn bằng điểm khuỷu (knee)
        của WCSS trên k = 2..``max_k``), ``max_k`` (mặc định 8), ``scale``
        (mặc định ``"zscore"``, xem ``prepare_cluster_matrix``), ``seed``
        (mặc định 42), ``fillna`` (số, tuỳ chọn), ``base`` (tuỳ chọn).
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[dict, dict]
        ({name: Series code cluster 1..k}, metadata câu SA mới với nhãn
        "Nhóm i" / "Cluster i").

    Raises
    ------
    DerivedConfigError
        Khi thiếu ``x``, câu trong ``x`` không tồn tại, hoặc có < 10 trường
        hợp đầy đủ.
    """
    from surveyflow.steps.analysis import methods as M
    refs = d.get("x") or []
    if not refs:
        raise DerivedConfigError(f"{where}: kmeans needs 'x'")
    cols: dict = {}
    for r in refs:
        if r in ctx.df.columns:
            cols[r] = pd.to_numeric(ctx.df[r], errors="coerce")
            continue
        m = ctx.meta(r, where)
        rc = m.get("rawdata_columns") or []
        if m.get("answer_type") in ("MA", "multiplenumber"):
            rc = list(_ma_col_map(rc).values())
        for c in rc:
            if c in ctx.df.columns:
                cols[c] = pd.to_numeric(ctx.df[c], errors="coerce")
    X = pd.DataFrame(cols)
    if d.get("fillna") is not None:
        X = X.fillna(float(d["fillna"]))
    X = X[ctx.mask(d.get("base"))].dropna()
    if len(X) < 10:
        raise DerivedConfigError(f"{where}: kmeans needs at least 10 complete cases, got {len(X)}")
    Z = M.prepare_cluster_matrix(X, d.get("scale", "zscore"))
    seed = int(d.get("seed", 42))
    k = d.get("k", "auto")
    if k == "auto":
        ks = list(range(2, max(3, int(d.get("max_k", 8))) + 1))
        k = M.knee(ks, [M.kmeans(Z, kk, seed=seed)[2] for kk in ks])
    k = int(k)
    lab, _, _ = M.kmeans(Z, k, seed=seed)
    out = pd.Series(np.nan, index=ctx.df.index)
    out[X.index] = lab + 1
    logger.info("%s: k-means k=%d on %d respondent(s)", where, k, len(X))
    return {d["name"]: out}, {"answer_type": "SA",
                              "choices_i18n": {str(i): {"vi": f"Nhóm {i}", "en": f"Cluster {i}"}
                                               for i in range(1, k + 1)},
                              "rawdata_columns": [d["name"]]}


_OP_FN = {"recode": _op_recode, "compute": _op_compute, "count_ma": _op_count_ma,
          "combine": _op_combine, "ranking_score": _op_ranking_score,
          "rim_weight": _op_rim_weight, "kmeans": _op_kmeans}


# ── stack: one row per respondent × item (product test, multi-brand) ──────────

def _rename_prefix(obj, old: str, new: str):
    """Thay tiền tố ``old`` bằng ``new`` trong tên cột / label / key (đệ quy trong list và dict).

    VD Q5_A_1 → LIKING_1. Chỉ thay khi chuỗi bằng đúng ``old`` hoặc bắt đầu
    bằng ``old + "_"``. Dùng bởi ``_build_stack`` để đổi tên biến nguồn thành
    tên biến stack.

    Parameters
    ----------
    obj : Any
        Chuỗi, list, dict (đệ quy cả key lẫn value), hoặc giá trị khác (trả nguyên).
    old : str
        Tiền tố cũ (label câu nguồn).
    new : str
        Tiền tố mới (tên biến stack).

    Returns
    -------
    Any
        Bản sao đã đổi tên, cùng kiểu với ``obj``.
    """
    if isinstance(obj, str):
        return new + obj[len(old):] if obj == old or obj.startswith(old + "_") else obj
    if isinstance(obj, list):
        return [_rename_prefix(v, old, new) for v in obj]
    if isinstance(obj, dict):
        return {_rename_prefix(k, old, new): _rename_prefix(v, old, new) for k, v in obj.items()}
    return obj


def _question_cols(m: dict) -> list[str]:
    """Danh sách mọi cột rawdata của 1 câu: ``rawdata_columns`` + ``rawdata_other_columns`` (không trùng).

    Parameters
    ----------
    m : dict
        Entry metadata của câu hỏi.

    Returns
    -------
    list[str]
        Tên cột, giữ thứ tự.
    """
    cols = list(m.get("rawdata_columns") or [])
    cols += [c for c in (m.get("rawdata_other_columns") or []) if c not in cols]
    return cols


def _build_stack(d: dict, ctx: _Ctx, where: str) -> "tuple[pd.DataFrame, dict]":
    """Phép ``stack``: dựng 1 dataset riêng, mỗi dòng = 1 respondent × 1 item.

    Dùng cho product test / nhiều brand: các câu lặp theo item (VD Q5_A, Q5_B)
    được gộp thành 1 biến (VD LIKING). Với item thứ k, mỗi biến lấy cột của
    ``sources[k]`` và đổi tên tiền tố thành ``name``. Một dòng item được giữ
    khi khớp ``filter`` của item (nếu có), không thì khi có ít nhất 1 giá trị
    không trống ở các biến (dòng rỗng bị bỏ). Giữ kèm cột hệ thống
    (``task_id``, ``profile_status``, ``date_time``) và cột của các câu
    ``keep``. Metadata mới gồm câu ID (SA, position 0), các câu ``keep`` và
    các biến stack (position 10001, 10002...), cộng key ``"stack"`` {name,
    id, n_items}.

    Parameters
    ----------
    d : dict
        Định nghĩa: ``name`` (tên dataset), ``id`` {name (mặc định
        ``"STACK_ID"``), title}, ``items`` [{code, label, filter}],
        ``variables`` [{name, title, sources: list label, đúng 1 câu mỗi
        item}], ``keep`` (list label câu giữ nguyên, tuỳ chọn).
    ctx : _Ctx
        Data + metadata đang được xây dựng.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[pd.DataFrame, dict]
        (DataFrame đã stack, metadata của dataset đó).

    Raises
    ------
    DerivedConfigError
        Khi thiếu ``items``/``variables``, số ``sources`` ≠ số item, tên
        biến không hợp lệ, các câu nguồn khác ``answer_type`` hoặc khác bộ
        cột (theo hậu tố), hoặc câu không tồn tại.
    """
    id_cfg = d.get("id") or {}
    id_name = str(id_cfg.get("name") or "STACK_ID")
    items = d.get("items") or []
    variables = d.get("variables") or []
    if len(items) < 1 or not variables:
        raise DerivedConfigError(f"{where}: stack needs 'items' and 'variables'")
    for v in variables:
        if len(v.get("sources") or []) != len(items):
            raise DerivedConfigError(
                f"{where}: variable '{v.get('name')}' needs one source per item "
                f"({len(items)}), got {len(v.get('sources') or [])}")
        if not _NAME_RE.match(str(v.get("name", ""))):
            raise DerivedConfigError(f"{where}: invalid variable name {v.get('name')!r}")

    sys_cols = [c for c in ("task_id", "profile_status", "date_time") if c in ctx.df.columns]
    keep_cols: list[str] = []
    keep_meta: dict = {}
    for q in d.get("keep") or []:
        m = ctx.meta(q, f"{where} keep")
        keep_cols += [c for c in _question_cols(m) if c in ctx.df.columns and c not in keep_cols]
        keep_meta[q] = m

    var_meta: dict = {}
    for v in variables:
        first = ctx.meta(v["sources"][0], where)
        suffixes = None
        for s in v["sources"]:
            m = ctx.meta(s, where)
            if m.get("answer_type") != first.get("answer_type"):
                raise DerivedConfigError(
                    f"{where}: '{v['name']}' sources mix answer types "
                    f"({first.get('answer_type')} vs {m.get('answer_type')} in '{s}')")
            sfx = sorted(c[len(s):] for c in m.get("rawdata_columns") or [])
            if suffixes is None:
                suffixes = sfx
            elif sfx != suffixes:
                raise DerivedConfigError(
                    f"{where}: '{v['name']}' sources do not have the same columns "
                    f"('{v['sources'][0]}' vs '{s}')")
        vm = _rename_prefix(json.loads(json.dumps(first)), v["sources"][0], v["name"])
        vm["label"] = v["name"]
        if v.get("title"):
            vm["question_i18n"] = _i18n(v["title"])
            vm["title_i18n"] = _i18n(v["title"])
        var_meta[v["name"]] = vm

    frames = []
    for k, it in enumerate(items):
        part = ctx.df[sys_cols + keep_cols].copy()
        part.insert(0, id_name, float(it["code"]))
        filled = pd.Series(False, index=ctx.df.index)
        for v in variables:
            src = v["sources"][k]
            m = ctx.meta(src, where)
            for c in _question_cols(m):
                if c in ctx.df.columns:
                    part[_rename_prefix(c, src, v["name"])] = ctx.df[c].values
                    s = ctx.df[c]
                    if s.dtype == object:
                        s = s.where(s.astype(str).str.strip() != "")
                    filled |= s.notna()
        flt = it.get("filter")
        rows = ctx.mask(flt) if flt else filled
        frames.append(part[rows.values])
    stacked = pd.concat(frames, ignore_index=True)

    md = {k: v for k, v in ctx.metadata.items() if k != "questions"}
    qs: dict = {}
    qs[f"stack_{id_name}"] = {
        "label": id_name, "answer_type": "SA", "position": 0,
        "question_i18n": _i18n(id_cfg.get("title") or id_name),
        "title_i18n": _i18n(id_cfg.get("title")) if id_cfg.get("title") else None,
        "choices_i18n": {str(it["code"]): _i18n(it.get("label", it["code"])) for it in items},
        "rawdata_columns": [id_name],
    }
    for q, m in keep_meta.items():
        qs[f"keep_{q}"] = m
    for i, (name, vm) in enumerate(var_meta.items(), 1):
        vm = dict(vm)
        vm["position"] = 10_000 + i
        qs[f"stack_{name}"] = vm
    md["questions"] = qs
    md["stack"] = {"name": d["name"], "id": id_name, "n_items": len(items)}
    logger.info("%s: stacked dataset '%s' — %d rows (%d respondents × %d items, empty dropped)",
                where, d["name"], len(stacked), len(ctx.df), len(items))
    return stacked, md


# ── ft_coded.csv (Workflow C / coder codeframe) → MA questions "<Q>_OE" ─────────

FT_CODED_FILE = "ft_coded.csv"
_FT_COL_RE = re.compile(r"^(.+)_c(\d+)$")


def load_ft_coded(df: pd.DataFrame, metadata: dict, data_dir: "str | Path") \
        -> "tuple[pd.DataFrame, dict]":
    """Thêm mọi câu FT đã code trong ``data_dir/ft_coded.csv`` thành câu MA ``<Q>_OE``.

    Cột ``<Q>_c<code>`` của ft_coded.csv → cột ``<Q>_OE_<code>``; nhãn code
    và tiêu đề lấy từ ``ft_codelist_<Q>.json`` (không có file → "Code N" và
    ``question_i18n`` của câu gốc). Ghép theo ``resp_id`` == ``task_id``
    (``resp_id`` trùng → giữ dòng cuối). Respondent không có trong file để
    trống (coi như không được hỏi). Câu mới có position = position lớn nhất
    + 500 trở đi. Trả nguyên input khi file không tồn tại, không có cột dạng
    ``<Q>_c<code>``, hoặc không ``resp_id`` nào khớp (kèm warning). Input
    không bị sửa.

    Gọi bởi ``Pipeline._apply_derived`` trước ``apply_derived`` (Workflow C).

    Parameters
    ----------
    df : pd.DataFrame
        Rawdata, phải có cột ``task_id``.
    metadata : dict
        Metadata đầy đủ (key ``"questions"``).
    data_dir : str | Path
        Thư mục ``data/`` chứa ``ft_coded.csv`` và ``ft_codelist_<Q>.json``.

    Returns
    -------
    tuple[pd.DataFrame, dict]
        (df + cột ``<Q>_OE_<code>``, metadata + câu ``ft_<Q>_OE``).

    Raises
    ------
    DerivedConfigError
        Khi ft_coded.csv thiếu cột ``resp_id``, rawdata không có ``task_id``,
        label ``<Q>_OE`` đã tồn tại trong metadata, hoặc cột mới trùng cột
        rawdata.
    """
    data_dir = Path(data_dir)
    path = data_dir / FT_CODED_FILE
    if not path.exists():
        return df, metadata
    coded = pd.read_csv(path, dtype={"resp_id": str}, encoding="utf-8-sig")
    if "resp_id" not in coded.columns:
        raise DerivedConfigError(f"{path}: missing 'resp_id' column")
    if "task_id" not in df.columns:
        raise DerivedConfigError(f"{path}: rawdata has no task_id to match resp_id")
    coded = coded.drop_duplicates("resp_id", keep="last").set_index("resp_id")
    groups: dict[str, list[tuple[str, str]]] = {}
    for c in coded.columns:
        m = _FT_COL_RE.match(c)
        if m:
            groups.setdefault(m.group(1), []).append((m.group(2), c))
    if not groups:
        return df, metadata

    md = json.loads(json.dumps(metadata))
    md.setdefault("questions", {})
    labels = {q.get("label") for q in md["questions"].values()}
    positions = [q.get("position") for q in md["questions"].values()
                 if isinstance(q.get("position"), (int, float))]
    pos = int(max(positions, default=0)) + 500
    ids = df["task_id"].astype(str)
    matched = ids.isin(coded.index)
    if not matched.any():
        logger.warning("%s: no resp_id matches rawdata task_id — coded FT not added", path)
        return df, metadata
    new_cols: dict = {}
    for q, members in groups.items():
        name = f"{q}_OE"
        if name in labels:
            raise DerivedConfigError(f"{path}: '{name}' already exists in metadata")
        members.sort(key=lambda t: int(t[0]))
        cl_path = data_dir / f"ft_codelist_{q}.json"
        cl = {}
        title = None
        if cl_path.exists():
            cj = json.loads(cl_path.read_text(encoding="utf-8"))
            cl = {str(e["code"]): e.get("label", e["code"]) for e in cj.get("codes", [])}
            title = cj.get("label")
        src_meta = next((m for m in md["questions"].values() if m.get("label") == q), {})
        qi = _i18n(title) if title else dict(src_meta.get("question_i18n") or {"vi": q, "en": q})
        cols = []
        for code, c in members:
            col = f"{name}_{code}"
            v = ids.map(pd.to_numeric(coded[c], errors="coerce"))
            new_cols[col] = v.where(matched)
            cols.append(col)
        md["questions"][f"ft_{name}"] = {
            "label": name, "answer_type": "MA", "position": pos,
            "question_i18n": qi, "title_i18n": src_meta.get("title_i18n"),
            "choices_i18n": {code: _i18n(cl.get(code, f"Code {code}")) for code, _ in members},
            "rawdata_columns": cols, "derived": {"op": "ft_coded"},
        }
        pos += 1
    clash = [c for c in new_cols if c in df.columns]
    if clash:
        raise DerivedConfigError(f"{path}: column(s) {clash[:5]} already exist in rawdata")
    logger.info("ft_coded.csv: %d coded FT question(s) added as <Q>_OE (%d/%d respondents matched)",
                len(groups), int(matched.sum()), len(df))
    return pd.concat([df, pd.DataFrame(new_cols, index=df.index)], axis=1), md


# ── main ──────────────────────────────────────────────────────────────────────

def apply_derived(df: pd.DataFrame, metadata: dict, config: list[dict],
                  datasets_out: "dict | None" = None) -> "tuple[pd.DataFrame, dict]":
    """Áp dụng toàn bộ derived.json, trả về (df + cột phái sinh, metadata + câu phái sinh).

    Hàm chính của module — ``Pipeline._apply_derived`` gọi sau
    ``load_ft_coded`` + ``load_derived_config``. Input không bị sửa (làm việc trên bản copy).
    Định nghĩa chạy theo thứ tự; mỗi biến mới được thêm vào metadata với key
    ``derived_<name>``, ``position`` = position lớn nhất + 1000 trở đi,
    ``derived: {"op": op}``, và tra cứu được ngay ở định nghĩa sau.

    Định nghĩa ``stack`` không thay đổi data chính: mỗi định nghĩa dựng 1
    dataset riêng ``(df, metadata)`` lưu vào *datasets_out* theo tên của nó
    (table item chọn dataset bằng ``"dataset": "<name>"``).

    Parameters
    ----------
    df : pd.DataFrame
        Rawdata gốc.
    metadata : dict
        Metadata gốc (key ``"questions"``).
    config : list[dict]
        List định nghĩa (từ ``load_derived_config``). Rỗng → trả nguyên input.
    datasets_out : dict | None, default None
        Dict nhận các dataset ``stack`` ({name: (df, metadata)}). ``None`` →
        stack vẫn được dựng (để kiểm tra lỗi) nhưng bị bỏ đi.

    Returns
    -------
    tuple[pd.DataFrame, dict]
        (df + cột phái sinh, metadata + câu phái sinh).

    Raises
    ------
    DerivedConfigError
        Khi có bất kỳ định nghĩa nào không hợp lệ: ``name`` sai định dạng
        hoặc đã tồn tại, ``op`` không thuộc ``OPS``, dataset stack trùng tên,
        cột mới trùng cột rawdata, hoặc lỗi riêng của từng phép.
    """
    if not config:
        return df, metadata
    md = json.loads(json.dumps(metadata))           # deep copy
    md.setdefault("questions", {})
    ctx = _Ctx(df.copy(), md)
    positions = [q.get("position") for q in md["questions"].values()
                 if isinstance(q.get("position"), (int, float))]
    next_pos = int(max(positions, default=0)) + 1000

    for i, d in enumerate(config, 1):
        name = str(d.get("name", ""))
        where = f"derived.json #{i} ({name or '?'})"
        if not _NAME_RE.match(name):
            raise DerivedConfigError(
                f"{where}: 'name' must start with a letter and use only letters, digits, _")
        op = d.get("op")
        if op not in OPS:
            raise DerivedConfigError(f"{where}: 'op' must be one of {list(OPS)}, got {op!r}")
        if op == "stack":
            if datasets_out is not None and name in datasets_out:
                raise DerivedConfigError(f"{where}: dataset '{name}' defined twice")
            sdf, smd = _build_stack(d, ctx, where)
            if datasets_out is not None:
                datasets_out[name] = (sdf, smd)
            continue
        if name in ctx.q_meta or name in ctx.df.columns:
            raise DerivedConfigError(f"{where}: '{name}' already exists in rawdata/metadata")

        cols, qmeta = _OP_FN[op](d, ctx, where)
        clash = [c for c in cols if c in ctx.df.columns]
        if clash:
            raise DerivedConfigError(f"{where}: column(s) {clash} already exist in rawdata")
        ctx.df = pd.concat([ctx.df, pd.DataFrame(cols, index=ctx.df.index)], axis=1)

        title = _i18n(d.get("title") or name)
        entry = {
            "label": name,
            "answer_type": qmeta["answer_type"],
            "position": next_pos,
            "question_i18n": title,
            "title_i18n": title if d.get("title") else None,
            "choices_i18n": qmeta["choices_i18n"],
            "rawdata_columns": qmeta["rawdata_columns"],
            "derived": {"op": op},
        }
        if d.get("scale_class"):
            entry["scale_class"] = d["scale_class"]
        if qmeta.get("weight_info"):
            entry["weight_info"] = qmeta["weight_info"]
        md["questions"][f"derived_{name}"] = entry
        next_pos += 1
        ctx.refresh()
        n_valid = int(pd.DataFrame(cols).notna().any(axis=1).sum())
        logger.info("derived %s (%s → %s): %d respondent(s) with a value",
                    name, op, qmeta["answer_type"], n_valid)

    return ctx.df, md
