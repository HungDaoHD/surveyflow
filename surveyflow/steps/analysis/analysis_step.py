"""Phân tích nâng cao — ``analysis/analysis.json`` → ``vX/analysis.xlsx``.

Vai trò
-------
Chạy các phân tích nâng cao trên **cùng data trong bộ nhớ** với bảng (biến
phái sinh, câu FT đã code, dataset stack, trọng số). ``Pipeline.run`` gọi
``load_analysis_config`` + ``run_analyses`` khi có cấu hình analysis; kết quả
là 1 file xlsx gồm sheet "Index" (mục lục có link) + 1 sheet mỗi phân tích
(thông tin chung, các bảng kết quả, biểu đồ). Phần tính toán nằm ở
``methods.py``; module này đọc cấu hình, lọc/weight data và ghi xlsx.

Cấu trúc ``analysis.json``
--------------------------
Là 1 **list** phân tích (hoặc dict ``{"analyses": [...]}``). Field chung:

- ``type`` (bắt buộc): 1 trong các loại bên dưới.
- ``name`` (bắt buộc, không trùng): tên sheet (ký tự cấm bị thay bằng ``_``,
  cắt 31 ký tự).
- ``title``: tiêu đề hiển thị đầu sheet và trong Index.
- ``filter``: filter theo cú pháp datatable (``and``/``or``/``not``/
  ``question``+``codes``/``range``).
- ``weight``: cột trọng số (trong rawdata hoặc ``weights.csv``), giống table.
- ``dataset``: tên 1 dataset stack định nghĩa trong derived.json
  (``"op": "stack"``); bỏ trống = data chính.

Tham chiếu biến (``y``, ``x``, ``overall``...) là tên cột rawdata hoặc label
câu hỏi (SA/NUM → 1 cột, MA → các cột 0/1, matrix → cột từng row,
multiplenumber → cột từng category). ``y`` nhiều cột → lấy trung bình theo
dòng.

Các loại (``"type"``):

penalty      Penalty / JAR: ``overall`` (liking tổng), ``attributes``
             [{question, jar: code JAR, groups: [{label, codes}] (mặc định
             "Too little"/"Too much" = code dưới/trên JAR, bỏ 98/99), label}],
             ``by`` (câu chia nhóm, tuỳ chọn), ``min_pct`` (0.2).
psm          Van Westendorp: ``too_cheap``, ``cheap``, ``expensive``,
             ``too_expensive``; ``invalid`` (``"error"`` mặc định |
             ``"drop"``), ``remove_outlier`` (true), ``outlier_k`` (1.5),
             ``outlier_scale`` (``"raw"`` | ``"log"``).
correlation  Tương quan từng x với y: ``y``, ``x``, ``method``
             (``"pearson"`` | ``"spearman"`` | ``"kendall"``).
regression   Hồi quy tuyến tính OLS/WLS: ``y``, ``x``.
kda          Key driver analysis: ``y``, ``x``, ``importance`` (``"beta"`` |
             ``"correlation"``), ``performance`` (tuỳ chọn, 1 cột mỗi driver).
ca           Correspondence analysis: ``matrix`` (câu Matrix_MA brand ×
             attribute) HOẶC ``brand`` + ``attributes``; ``dims`` (2),
             ``nearest`` (3).
kmeans       Phân khúc k-means: ``x``, ``k`` (số hoặc ``"auto"``), ``max_k``
             (8), ``scale`` (``"zscore"`` | ``"none"``), ``seed`` (42),
             ``fillna``.

Ví dụ::

    [
      {"type": "kda", "name": "KDA", "title": "Driver của hài lòng",
       "y": "Q10", "x": ["Q11_1", "Q11_2", "Q11_3"], "weight": "w_total"},
      {"type": "psm", "name": "PSM", "too_cheap": "P1", "cheap": "P2",
       "expensive": "P3", "too_expensive": "P4", "invalid": "drop"}
    ]

Xem CLAUDE.md (mục "Workflow E — Phân tích nâng cao") để có schema từng loại.
"""
from __future__ import annotations

import json
import logging
import re
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference, ScatterChart, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from surveyflow.steps.analysis import methods as M
from surveyflow.steps.table.banner_builder import _ma_col_map, eval_filter

logger = logging.getLogger(__name__)

ANALYSIS_FILE = "analysis.json"
TYPES = ("penalty", "psm", "correlation", "regression", "kda", "ca", "kmeans")
_BOLD = Font(bold=True)
_HDR = PatternFill("solid", fgColor="BDD7EE")
_TITLE = Font(bold=True, size=13, color="1F4E79")


class AnalysisConfigError(ValueError):
    """Lỗi 1 mục trong analysis.json không hợp lệ.

    Raise bởi các hàm trong module khi thiếu field, sai loại, tham chiếu không
    tồn tại... Thông báo bắt đầu bằng vị trí, VD ``"analysis.json #2 (KDA): ..."``.
    Là subclass của ``ValueError``.
    """


def load_analysis_config(source: "str | Path | list | None") -> list[dict]:
    """Đọc cấu hình analysis.json thành list phân tích.

    Gọi bởi ``Pipeline.run`` trước ``run_analyses``.

    Parameters
    ----------
    source : str | Path | list | None
        Đường dẫn file analysis.json, hoặc list phân tích có sẵn (trả nguyên),
        hoặc ``None`` (→ ``[]``). File có thể là list hoặc dict
        ``{"analyses": [...]}``.

    Returns
    -------
    list[dict]
        Danh sách phân tích, giữ nguyên thứ tự.

    Raises
    ------
    AnalysisConfigError
        Khi nội dung file không phải list.
    """
    if source is None:
        return []
    if isinstance(source, list):
        return source
    cfg = json.loads(Path(source).read_text(encoding="utf-8"))
    if isinstance(cfg, dict):
        cfg = cfg.get("analyses", [])
    if not isinstance(cfg, list):
        raise AnalysisConfigError(f"{source}: expected a list of analyses")
    return cfg


# ── data access ───────────────────────────────────────────────────────────────

class _Data:
    """Truy cập data cho 1 phân tích: df + metadata + bảng tra label/nhãn cột.

    ``run_analyses`` tạo 1 ``_Data`` cho mỗi phân tích (tạo lại sau khi lọc
    filter / gắn weight) rồi truyền cho hàm ``_run_*`` tương ứng.
    """

    def __init__(self, df: pd.DataFrame, metadata: dict, lang: str):
        """Khởi tạo và dựng bảng tra cứu.

        Parameters
        ----------
        df : pd.DataFrame
            Data của phân tích (đã lọc filter nếu có).
        metadata : dict
            Metadata tương ứng (data chính hoặc dataset stack).
        lang : str
            Ngôn ngữ nhãn, ``"vi"`` hoặc ``"en"``.
        """
        from surveyflow.steps.export import column_info
        from surveyflow.steps.table.table_step import _build_lookup_maps
        self.df = df
        self.md = metadata
        self.col_map, self.q_meta = _build_lookup_maps(metadata)
        self.info = column_info(metadata, lang)
        self.lang = lang

    def label(self, col: str) -> str:
        """Nhãn hiển thị của 1 cột rawdata (từ ``column_info``); không có thì trả tên cột.

        Parameters
        ----------
        col : str
            Tên cột rawdata.

        Returns
        -------
        str
            Nhãn cột theo ``lang``.
        """
        return (self.info.get(col) or {}).get("label") or col

    def qtitle(self, q: str) -> str:
        """Tiêu đề của 1 câu hỏi: ``title_i18n`` → ``question_i18n`` → chính label.

        Parameters
        ----------
        q : str
            Label câu hỏi.

        Returns
        -------
        str
            Tiêu đề theo ``lang`` (fallback ``en`` rồi ``vi``).
        """
        m = self.q_meta.get(q) or {}
        t = m.get("title_i18n") or m.get("question_i18n") or {}
        return (t.get(self.lang) or t.get("en") or t.get("vi") or q) if isinstance(t, dict) else str(t)

    def expand(self, ref: str, where: str) -> "list[str]":
        """Các cột nằm sau 1 tham chiếu: tên cột df, hoặc label câu hỏi.

        SA/NUM → 1 cột, MA → các cột 0/1, Matrix_SA/Matrix_NUM → cột đầu
        tiên của từng row, multiplenumber → các cột category. Chỉ giữ các cột
        có trong df.

        Parameters
        ----------
        ref : str
            Tên cột rawdata hoặc label câu hỏi.
        where : str
            Nhãn vị trí dùng trong thông báo lỗi, VD "analysis.json #2 (KDA)".

        Returns
        -------
        list[str]
            Tên các cột.

        Raises
        ------
        AnalysisConfigError
            Khi không có cột/câu tên ``ref``, hoặc câu đó không có cột nào trong data.
        """
        if ref in self.df.columns:
            return [ref]
        m = self.q_meta.get(ref)
        if not m:
            raise AnalysisConfigError(f"{where}: no column or question named '{ref}'")
        atype = m.get("answer_type")
        cols = m.get("rawdata_columns") or []
        if atype in ("MA", "multiplenumber"):
            cols = list(_ma_col_map(cols).values())
        elif atype in ("Matrix_SA", "Matrix_NUM"):
            cols = [c for sq in (m.get("sub_questions") or {}).values()
                    for c in (sq.get("rawdata_columns") or [])[:1]] or cols
        cols = [c for c in cols if c in self.df.columns]
        if not cols:
            raise AnalysisConfigError(f"{where}: '{ref}' has no column in the data")
        return cols

    def num(self, col: str) -> pd.Series:
        """Cột ``col`` của df dạng số (giá trị không phải số → NaN)."""
        return pd.to_numeric(self.df[col], errors="coerce")

    def frame(self, refs: "list[str]", where: str) -> pd.DataFrame:
        """DataFrame số gồm mọi cột của các tham chiếu (mở bằng ``expand``, không trùng).

        Parameters
        ----------
        refs : list[str]
            Danh sách tên cột / label câu hỏi.
        where : str
            Nhãn vị trí dùng trong thông báo lỗi.

        Returns
        -------
        pd.DataFrame
            Mỗi cột 1 biến số, giữ thứ tự.

        Raises
        ------
        AnalysisConfigError
            Khi 1 tham chiếu không hợp lệ (xem ``expand``).
        """
        cols: list[str] = []
        for r in refs:
            cols += [c for c in self.expand(r, where) if c not in cols]
        return pd.DataFrame({c: self.num(c) for c in cols})

    def y(self, refs, where: str) -> pd.Series:
        """Biến phụ thuộc (y): 1 cột, hoặc trung bình theo dòng nếu tham chiếu ra nhiều cột.

        Parameters
        ----------
        refs : str | list[str] | None
            1 tham chiếu hoặc list tham chiếu (tên cột / label câu).
        where : str
            Nhãn vị trí dùng trong thông báo lỗi.

        Returns
        -------
        pd.Series
            Giá trị y cho mỗi respondent.

        Raises
        ------
        AnalysisConfigError
            Khi ``refs`` rỗng ("'y' is required") hoặc tham chiếu không hợp lệ.
        """
        refs =[refs] if isinstance(refs, str) else list(refs or [])
        if not refs:
            raise AnalysisConfigError(f"{where}: 'y' is required")
        f = self.frame(refs, where)
        return f.mean(axis=1) if f.shape[1] > 1 else f.iloc[:, 0]


# ── runners: each returns (blocks, info) ──────────────────────────────────────
# a block = ("table", title, DataFrame) | ("chart", kind, payload)

def _run_penalty(a: dict, d: _Data, w, where):
    """Chạy phân tích ``penalty`` (JAR / mean-drop), xem ``methods.penalty``.

    Mỗi attribute: cột JAR = cột đầu tiên của ``question``; nếu không khai
    ``groups`` thì tự tạo "Too little" (code < JAR nhỏ nhất) và "Too much"
    (code > JAR lớn nhất) từ ``choices_i18n``, bỏ 98/99. Có ``by`` → 1 bảng
    cho mỗi code của câu ``by``.

    Parameters
    ----------
    a : dict
        Mục analysis.json: ``overall`` (bắt buộc), ``attributes`` (bắt buộc,
        [{question, jar, groups, label}]), ``by`` (tuỳ chọn), ``min_pct``
        (float, mặc định 0.2).
    d : _Data
        Data của phân tích.
    w : pd.Series | None
        Trọng số (``None`` = không weight).
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[list, dict]
        (blocks, info): blocks = list ``("table", tiêu đề, DataFrame)``; info =
        ``{"n": số người có overall}``.

    Raises
    ------
    AnalysisConfigError
        Khi thiếu ``attributes`` hoặc 1 attribute thiếu ``jar``, hoặc tham
        chiếu không hợp lệ.
    """
    ol =d.y(a.get("overall"), f"{where} overall")
    attrs = a.get("attributes") or []
    if not attrs:
        raise AnalysisConfigError(f"{where}: 'attributes' is required")
    jars = []
    for at in attrs:
        q = at.get("question")
        col = d.expand(q, where)[0]
        jar = at.get("jar")
        if jar is None:
            raise AnalysisConfigError(f"{where}: attribute '{q}' needs 'jar' (JAR code list)")
        jar = [float(c) for c in (jar if isinstance(jar, list) else [jar])]
        groups = at.get("groups")
        if not groups:
            codes = sorted(float(c) for c in ((d.q_meta.get(q) or {}).get("choices_i18n") or {})
                           if float(c) not in (98, 99))
            if not codes:            # raw column without metadata → codes seen in the data
                codes = sorted(float(c) for c in d.num(col).dropna().unique()
                               if float(c) not in (98, 99))
            lo = [c for c in codes if c < min(jar)]
            hi = [c for c in codes if c > max(jar)]
            groups = [g for g in ({"label": "Too little", "codes": lo},
                                  {"label": "Too much", "codes": hi}) if g["codes"]]
        jars.append({"name": q, "label": at.get("label") or d.qtitle(q), "x": d.num(col),
                     "jar": jar, "groups": [{"label": g["label"],
                                             "codes": [float(c) for c in g["codes"]]} for g in groups]})
    by = a.get("by")
    min_pct = float(a.get("min_pct", 0.2))
    if not by:
        res = M.penalty(ol, jars, w, min_pct)
        return [("table", "Penalty", res)], {"n": int(ol.notna().sum())}
    bcol = d.expand(by, where)[0]
    bx = d.num(bcol)
    ch = (d.q_meta.get(by) or {}).get("choices_i18n") or {}
    blocks = []
    for code in sorted(bx.dropna().unique()):
        m = bx == code
        sub = [{**j, "x": j["x"][m]} for j in jars]
        res = M.penalty(ol[m], sub, None if w is None else w[m], min_pct)
        lab = ch.get(str(int(code)) if float(code).is_integer() else str(code)) or {}
        name = (lab.get(d.lang) or lab.get("en") or lab.get("vi")) if isinstance(lab, dict) else None
        blocks.append(("table", f"{by} = {name or code}", res))
    return blocks, {"n": int(ol.notna().sum())}


def _run_psm(a: dict, d: _Data, w, where):
    """Chạy phân tích ``psm`` (Van Westendorp), xem ``methods.psm``.

    Kiểm tra thứ tự too_cheap < cheap < expensive < too_expensive (và
    too_cheap > 0 khi ``outlier_scale="log"``). Người có trả lời nhưng sai
    thứ tự: ``invalid="error"`` (mặc định) → lỗi kèm tối đa 10 task_id;
    ``"drop"`` → bỏ đi kèm warning. Người bỏ trống toàn bộ cũng bị loại.

    Parameters
    ----------
    a : dict
        Mục analysis.json: ``too_cheap``, ``cheap``, ``expensive``,
        ``too_expensive`` (bắt buộc, mỗi cái 1 tham chiếu), ``invalid``
        (``"error"`` | ``"drop"``), ``remove_outlier`` (bool, mặc định True),
        ``outlier_k`` (float, 1.5), ``outlier_scale`` (``"raw"`` | ``"log"``).
    d : _Data
        Data của phân tích.
    w : pd.Series | None
        Trọng số (``None`` = không weight).
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[list, dict]
        (blocks, info): bảng "Price points", "Respondents", "Cumulative
        curves" + chart ``"psm"``; info = ``{"n": số người dùng để tính}``.

    Raises
    ------
    AnalysisConfigError
        Khi thiếu 1 trong 4 câu giá, hoặc có người sai thứ tự và
        ``invalid="error"``.
    """
    cols ={k: d.expand(a.get(k) or "", f"{where} {k}")[0] if a.get(k) else None for k in M.PSM_KEYS}
    missing = [k for k, v in cols.items() if not v]
    if missing:
        raise AnalysisConfigError(f"{where}: psm needs {list(M.PSM_KEYS)}, missing {missing}")
    pr = pd.DataFrame({k: d.num(c) for k, c in cols.items()})
    valid = ((pr["too_cheap"] < pr["cheap"]) & (pr["cheap"] < pr["expensive"])
             & (pr["expensive"] < pr["too_expensive"]))
    if a.get("outlier_scale") == "log":
        valid &= pr["too_cheap"] > 0
    answered = pr.notna().any(axis=1)
    bad = answered & ~valid
    if bad.any():
        ids = (d.df.loc[bad[bad].index, "task_id"].astype(str).tolist()[:10]
               if "task_id" in d.df.columns else bad[bad].index.tolist()[:10])
        msg = (f"{where}: {int(bad.sum())} respondent(s) do not answer "
               f"too_cheap < cheap < expensive < too_expensive (e.g. task_id {ids})")
        if a.get("invalid", "error") == "error":
            raise AnalysisConfigError(msg + " — fix the data, exclude them with 'filter', "
                                            "or set \"invalid\": \"drop\"")
        logger.warning("%s — dropped", msg)
    pr = pr[valid]
    res = M.psm(pr, None if w is None else w[pr.index], bool(a.get("remove_outlier", True)),
                float(a.get("outlier_k", 1.5)), a.get("outlier_scale", "raw"))
    points = pd.DataFrame({
        "point": ["Point of Marginal Cheapness (PMC)", "Optimal Price Point (OPP)",
                  "Indifference Price Point (IDP)", "Point of Marginal Expensiveness (PME)"],
        "price": [res["PMC"], res["OPP"], res["IDP"], res["PME"]]})
    counts = pd.DataFrame({"item": ["answered", "invalid order", "outliers removed", "used"],
                           "n": [int(answered.sum()), int(bad.sum()), res["n_outliers"], res["n_used"]]})
    return ([("table", "Price points", points), ("table", "Respondents", counts),
             ("table", "Cumulative curves", res["curves"]), ("chart", "psm", res["curves"])],
            {"n": res["n_used"]})


def _run_corr(a: dict, d: _Data, w, where):
    """Chạy phân tích ``correlation``: tương quan từng x với y, xem ``methods.correlation``.

    Parameters
    ----------
    a : dict
        Mục analysis.json: ``y``, ``x`` (list tham chiếu), ``method``
        (``"pearson"`` mặc định | ``"spearman"`` | ``"kendall"``).
    d : _Data
        Data của phân tích.
    w : pd.Series | None
        Trọng số (chỉ áp dụng cho pearson).
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[list, dict]
        (1 bảng tương quan kèm cột ``label``, ``{"n": số người có y}``).

    Raises
    ------
    AnalysisConfigError
        Khi ``method`` không hợp lệ, thiếu ``y`` hoặc tham chiếu sai.
    """
    method =a.get("method", "pearson")
    if method not in M.CORR_METHODS:
        raise AnalysisConfigError(f"{where}: method must be one of {M.CORR_METHODS}")
    y = d.y(a.get("y"), where)
    X = d.frame(a.get("x") or [], where)
    res = M.correlation(y, {c: X[c] for c in X.columns}, method, w)
    res.insert(1, "label", [d.label(c) for c in res["variable"]])
    return [("table", f"Correlation ({method}) with {', '.join(_as_list(a.get('y')))}", res)], \
        {"n": int(y.notna().sum())}


def _run_reg(a: dict, d: _Data, w, where):
    """Chạy phân tích ``regression`` (OLS, WLS khi có weight), xem ``methods.regression``.

    Parameters
    ----------
    a : dict
        Mục analysis.json: ``y``, ``x`` (list tham chiếu).
    d : _Data
        Data của phân tích.
    w : pd.Series | None
        Trọng số (``None`` = OLS).
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[list, dict]
        (bảng "Model fit" (n, R², Adjusted R²) + "Coefficients", ``{"n": n}``).

    Raises
    ------
    AnalysisConfigError
        Khi thiếu ``y`` hoặc tham chiếu sai.
    ValueError
        Từ ``methods.regression`` khi không đủ trường hợp đầy đủ.
    """
    y =d.y(a.get("y"), where)
    X = d.frame(a.get("x") or [], where)
    res = M.regression(y, X, w)
    tab = res["coefficients"]
    tab.insert(1, "label", [d.label(c) if c != "(Intercept)" else "" for c in tab["variable"]])
    fit = pd.DataFrame({"stat": ["n", "R²", "Adjusted R²"],
                        "value": [res["n"], res["r2"], res["adj_r2"]]})
    return [("table", "Model fit", fit), ("table", "Coefficients", tab)], {"n": res["n"]}


def _run_kda(a: dict, d: _Data, w, where):
    """Chạy ``kda`` (key driver analysis), xem ``methods.kda``.

    ``performance`` (nếu có) phải ra đúng 1 cột cho mỗi driver trong ``x``,
    theo cùng thứ tự; giá trị performance = trung bình (có weight) mỗi cột.

    Parameters
    ----------
    a : dict
        Mục analysis.json: ``y``, ``x`` (list driver), ``importance``
        (``"beta"`` mặc định | ``"correlation"``), ``performance`` (tuỳ chọn).
    d : _Data
        Data của phân tích.
    w : pd.Series | None
        Trọng số (``None`` = không weight).
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[list, dict]
        (bảng "Key drivers" + chart ``"kda"``, ``{"n": số người có y}``).

    Raises
    ------
    AnalysisConfigError
        Khi số cột ``performance`` ≠ số driver, thiếu ``y`` hoặc tham chiếu sai.
    ValueError
        Từ ``methods.kda`` khi ``importance`` không hợp lệ.
    """
    y =d.y(a.get("y"), where)
    X = d.frame(a.get("x") or [], where)
    perf = None
    if a.get("performance"):
        P = d.frame(a["performance"], where)
        if P.shape[1] != X.shape[1]:
            raise AnalysisConfigError(f"{where}: 'performance' must have one column per driver "
                                      f"({X.shape[1]}), got {P.shape[1]}")
        perf = pd.Series([M.wmean(P[c], w) for c in P.columns], index=X.columns)
    res = M.kda(y, X, perf, a.get("importance", "beta"), w)
    res.insert(1, "label", [d.label(c) for c in res["variable"]])
    return [("table", "Key drivers", res), ("chart", "kda", res)], {"n": int(y.notna().sum())}


def _run_ca(a: dict, d: _Data, w, where):
    """Chạy ``ca`` (correspondence analysis), xem ``methods.correspondence``.

    Dựng bảng đếm (có weight) attribute × brand theo 1 trong 2 cách:
    ``matrix`` = câu Matrix_MA (row = brand, column = attribute); hoặc
    ``brand`` (câu SA brand) + ``attributes`` (các cột 0/1), đếm người thuộc
    brand đó có chọn attribute. Nhãn attribute ở cách 2 = phần sau " — "
    cuối cùng của nhãn cột.

    Parameters
    ----------
    a : dict
        Mục analysis.json: ``matrix`` HOẶC ``brand`` + ``attributes``;
        ``dims`` (int, mặc định 2), ``nearest`` (int, mặc định 3).
    d : _Data
        Data của phân tích.
    w : pd.Series | None
        Trọng số (``None`` = đếm người).
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[list, dict]
        (bảng "Inertia", "Coordinates", "Nearest attributes", "Contingency
        table" + chart ``"ca"``, ``{"n": số dòng data}``).

    Raises
    ------
    AnalysisConfigError
        Khi ``matrix`` không phải Matrix_MA, hoặc thiếu cả ``matrix`` lẫn
        ``brand``/``attributes``.
    ValueError
        Từ ``methods.correspondence`` khi bảng có < 2 hàng/cột có số đếm.
    """
    if a.get("matrix"):
        q = a["matrix"]
        m = d.q_meta.get(q) or {}
        if m.get("answer_type") != "Matrix_MA":
            raise AnalysisConfigError(f"{where}: 'matrix' must be a Matrix_MA question (brand × attribute)")
        ch = m.get("choices_i18n") or {}
        cols_lbl = {k: _txt(v, d.lang, k) for k, v in (ch.get("columns") or {}).items()}
        data = {}
        for sq in (m.get("sub_questions") or {}).values():
            brand = _txt(sq.get("row_label"), d.lang, sq.get("label", ""))
            cm = _ma_col_map(sq.get("rawdata_columns") or [])
            data[brand] = {cols_lbl.get(code, code): _wcount(d.num(col) == 1, w)
                           for code, col in cm.items() if col in d.df.columns}
        table = pd.DataFrame(data).fillna(0)          # attributes × brands
    else:
        brand, attrs = a.get("brand"), a.get("attributes")
        if not brand or not attrs:
            raise AnalysisConfigError(f"{where}: ca needs 'matrix' or 'brand' + 'attributes'")
        b = d.num(d.expand(brand, where)[0])
        bch = (d.q_meta.get(brand) or {}).get("choices_i18n") or {}
        acols = d.expand(attrs, where) if isinstance(attrs, str) else d.frame(attrs, where).columns
        data = {}
        for code in sorted(b.dropna().unique()):
            key = str(int(code)) if float(code).is_integer() else str(code)
            bl = _txt(bch.get(key), d.lang, key)
            data[bl] = {d.label(c).split(" — ")[-1]: _wcount((b == code) & (d.num(c) == 1), w)
                        for c in acols}
        table = pd.DataFrame(data).fillna(0)
    res = M.correspondence(table, int(a.get("dims", 2)), int(a.get("nearest", 3)))
    rows = res["rows"].assign(type="Attribute")
    cols = res["cols"].assign(type="Brand")
    coords = pd.concat([cols, rows]).reset_index().rename(columns={"index": "point"})
    near = pd.DataFrame({"brand": list(res["nearest"]),
                         "nearest attributes": [", ".join(v) for v in res["nearest"].values()]})
    return ([("table", "Inertia", res["inertia"]), ("table", "Coordinates", coords),
             ("table", "Nearest attributes", near),
             ("table", "Contingency table", res["table"].reset_index().rename(columns={"index": "attribute"})),
             ("chart", "ca", coords)], {"n": int(len(d.df))})


def _run_kmeans(a: dict, d: _Data, w, where):
    """Chạy ``kmeans``: phân khúc và mô tả (profile) từng cluster.

    Chỉ dùng trường hợp đầy đủ (sau ``fillna``). Luôn tính WCSS cho k =
    2..max(3, ``max_k``) để vẽ elbow; ``k="auto"`` → chọn bằng ``methods.knee``.
    Cùng thuật toán với phép ``kmeans`` trong derived.json. Không dùng trọng
    số (``w`` bị bỏ qua).

    Parameters
    ----------
    a : dict
        Mục analysis.json: ``x`` (list tham chiếu), ``k`` (int hoặc
        ``"auto"`` mặc định), ``max_k`` (8), ``scale`` (``"zscore"`` |
        ``"none"``), ``seed`` (42), ``fillna`` (số, tuỳ chọn).
    d : _Data
        Data của phân tích.
    w : pd.Series | None
        Trọng số (``"weight"`` của phân tích): tâm cluster, WCSS, profile và %
        kích thước nhóm đều tính có trọng số; cột ``n`` vẫn là số người thật.
    where : str
        Nhãn vị trí dùng trong thông báo lỗi.

    Returns
    -------
    tuple[list, dict]
        (bảng "Cluster sizes", "Profile (mean of each variable)", "Elbow
        (chosen k = k)" + chart ``"elbow"``, ``{"n": số người, "k": k}``).

    Raises
    ------
    AnalysisConfigError
        Khi có < 10 trường hợp đầy đủ hoặc tham chiếu sai.
    """
    X =d.frame(a.get("x") or [], where)
    if a.get("fillna") is not None:
        X = X.fillna(float(a["fillna"]))
    X = X.dropna()
    if len(X) < 10:
        raise AnalysisConfigError(f"{where}: k-means needs at least 10 complete cases, got {len(X)}")
    Z = M.prepare_cluster_matrix(X, a.get("scale", "zscore"))
    seed = int(a.get("seed", 42))
    max_k = int(a.get("max_k", 8))
    ww = None if w is None else w.loc[X.index].to_numpy(dtype=float)
    ks = list(range(2, max(3, max_k) + 1))
    wcss = [M.kmeans(Z, k, seed=seed, w=ww)[2] for k in ks]
    k = a.get("k", "auto")
    k = M.knee(ks, wcss) if k == "auto" else int(k)
    lab, _, _ = M.kmeans(Z, k, seed=seed, w=ww)
    seg = pd.Series(lab + 1, index=X.index)
    wt = pd.Series(1.0 if ww is None else ww, index=X.index)

    def _wm(frame: pd.DataFrame) -> pd.Series:
        """Mean có trọng số của từng cột trong *frame* (trọng số = 1 khi không weight)."""
        ws = wt.loc[frame.index]
        return frame.mul(ws, axis=0).sum() / ws.sum()

    prof = pd.DataFrame({f"Cluster {c}": _wm(X[seg == c]) for c in sorted(seg.unique())})
    prof.insert(0, "Total", _wm(X))
    prof.insert(0, "label", [d.label(c) for c in prof.index])
    size = seg.value_counts().sort_index()
    wsize = wt.groupby(seg).sum().reindex(size.index)
    sizes = pd.DataFrame({"cluster": [f"Cluster {c}" for c in size.index], "n": size.values,
                          "pct": (wsize / wsize.sum()).values})
    elbow = pd.DataFrame({"k": ks, "wcss": wcss})
    return ([("table", "Cluster sizes", sizes), ("table", "Profile (mean of each variable)",
                                                  prof.reset_index().rename(columns={"index": "variable"})),
             ("table", f"Elbow (chosen k = {k})", elbow), ("chart", "elbow", elbow)],
            {"n": len(X), "k": k})


_RUNNERS = {"penalty": _run_penalty, "psm": _run_psm, "correlation": _run_corr,
            "regression": _run_reg, "kda": _run_kda, "ca": _run_ca, "kmeans": _run_kmeans}


def _txt(v, lang, fallback=""):
    """Lấy chuỗi từ nhãn ``v`` (dict i18n hoặc chuỗi) theo ``lang`` (fallback ``en``/``vi``); rỗng → ``fallback`` (mặc định "")."""
    if isinstance(v, dict):
        return v.get(lang) or v.get("en") or v.get("vi") or fallback
    return v or fallback


def _as_list(v):
    """Chuẩn hoá ``v`` thành list: chuỗi → [chuỗi], None → [], iterable → list."""
    return [v] if isinstance(v, str) else list(v or [])


def _wcount(mask: pd.Series, w) -> float:
    """Đếm số True trong ``mask`` (NA = False); có trọng số ``w`` (Series hoặc None) thì cộng trọng số."""
    mask = mask.fillna(False)
    return float(mask.sum()) if w is None else float(w[mask].sum())


# ── xlsx ──────────────────────────────────────────────────────────────────────

def _write_table(ws, r: int, title: str, df: pd.DataFrame) -> "tuple[int, int, int]":
    """Ghi 1 bảng kết quả vào sheet: dòng tiêu đề, dòng header, rồi dữ liệu.

    Kiểu numpy được đổi sang kiểu Python (NaN → ô trống). Số thực có format
    ``0.0%`` nếu tên cột bắt đầu bằng ``pct`` hoặc là 1 trong 4 cột PSM, còn
    lại ``0.000``. Độ rộng cột tối thiểu 14.

    Parameters
    ----------
    ws : openpyxl Worksheet
        Sheet đích.
    r : int
        Dòng bắt đầu (dòng tiêu đề).
    title : str
        Tiêu đề bảng (in đậm).
    df : pd.DataFrame
        Bảng cần ghi (không ghi index).

    Returns
    -------
    tuple[int, int, int]
        (dòng dữ liệu đầu, dòng dữ liệu cuối, dòng trống tiếp theo cho bảng sau
        — chừa 1 dòng trống).
    """
    ws.cell(r, 1, title).font = _BOLD
    r += 1
    for j, c in enumerate(df.columns, 1):
        cell = ws.cell(r, j, str(c))
        cell.font, cell.fill = _BOLD, _HDR
    first = r + 1
    for i, row in enumerate(df.itertuples(index=False), first):
        for j, v in enumerate(row, 1):
            if isinstance(v, (np.floating, float)):
                v = None if pd.isna(v) else float(v)
            elif isinstance(v, np.integer):
                v = int(v)
            elif isinstance(v, (np.bool_, bool)):
                v = bool(v)
            cell = ws.cell(i, j, v)
            if isinstance(v, float):
                name = str(df.columns[j - 1]).lower()
                cell.number_format = "0.0%" if name.startswith("pct") or name in (
                    "too_cheap", "cheap", "expensive", "too_expensive") else "0.000"
    for j in range(1, len(df.columns) + 1):
        ws.column_dimensions[get_column_letter(j)].width = max(
            ws.column_dimensions[get_column_letter(j)].width or 0, 14)
    return first, first + len(df) - 1, r + len(df) + 2


def _scatter(ws, anchor: str, first: int, last: int, xcol: int, ycol: int, namecol: int, title: str,
             xt: str, yt: str):
    """Vẽ scatter chart: mỗi dòng dữ liệu là 1 series 1 điểm, nhãn điểm = tên series.

    Dùng cho bản đồ KDA và CA.

    Parameters
    ----------
    ws : openpyxl Worksheet
        Sheet chứa dữ liệu và chart.
    anchor : str
        Ô neo chart, VD ``"H2"``.
    first : int
        Dòng dữ liệu đầu.
    last : int
        Dòng dữ liệu cuối.
    xcol : int
        Cột (1-based) chứa giá trị trục x.
    ycol : int
        Cột (1-based) chứa giá trị trục y.
    namecol : int
        Cột (1-based) chứa tên điểm.
    title : str
        Tiêu đề chart.
    xt : str
        Tiêu đề trục x.
    yt : str
        Tiêu đề trục y.
    """
    ch = ScatterChart()
    ch.title, ch.style, ch.legend = title, 13, None
    ch.x_axis.title, ch.y_axis.title = xt, yt
    ch.height, ch.width = 12, 20
    for r in range(first, last + 1):
        s = Series(Reference(ws, min_col=ycol, min_row=r), Reference(ws, min_col=xcol, min_row=r),
                   title_from_data=False)
        s.tx = SeriesLabel(v=str(ws.cell(r, namecol).value))
        s.marker.symbol = "circle"
        s.graphicalProperties.line.noFill = True
        s.dLbls = DataLabelList()
        s.dLbls.showSerName = True
        s.dLbls.showVal = False
        ch.series.append(s)
    ws.add_chart(ch, anchor)


def _write_analysis(ws, a: dict, blocks, info: dict) -> None:
    """Ghi 1 sheet phân tích: tiêu đề, thông tin chung, các bảng, rồi chart.

    Thông tin chung: Type, Filter (JSON hoặc "No filter"), Weight (hoặc
    "Unweighted"), Dataset (hoặc "main"), n. Chart đặt bên phải bảng rộng
    nhất: ``psm`` → line chart 4 đường cong, ``kda`` → scatter importance_z ×
    performance_z, ``ca`` → scatter Dim 1 × Dim 2, ``elbow`` → line WCSS.

    Parameters
    ----------
    ws : openpyxl Worksheet
        Sheet đích (đã tạo).
    a : dict
        Mục analysis.json (dùng ``title``/``name``, ``type``, ``filter``,
        ``weight``, ``dataset``).
    blocks : list
        Kết quả của hàm ``_run_*``: ``("table", tiêu đề, DataFrame)`` hoặc
        ``("chart", loại, payload)``.
    info : dict
        Thông tin kèm theo, ít nhất ``"n"``.
    """
    ws.cell(1, 1, a.get("title") or a["name"]).font = _TITLE
    meta = [("Type", a["type"]), ("Filter", json.dumps(a.get("filter"), ensure_ascii=False)
                                  if a.get("filter") else "No filter"),
            ("Weight", a.get("weight") or "Unweighted"), ("Dataset", a.get("dataset") or "main"),
            ("n", info.get("n"))]
    for i, (k, v) in enumerate(meta, 2):
        ws.cell(i, 1, k).font = _BOLD
        ws.cell(i, 2, v)
    r = len(meta) + 3
    pos: dict = {}
    for b in blocks:
        if b[0] == "table":
            first, last, r = _write_table(ws, r, b[1], b[2])
            pos[b[1]] = (first, last, list(b[2].columns))
    anchor = f"{get_column_letter(len(max((p[2] for p in pos.values()), key=len)) + 2)}2" if pos else "H2"
    for b in blocks:
        if b[0] != "chart":
            continue
        kind = b[1]
        if kind == "psm":
            first, last, cols = pos["Cumulative curves"]
            ch = LineChart()
            ch.title, ch.height, ch.width = "Van Westendorp PSM", 12, 20
            data = Reference(ws, min_col=2, max_col=5, min_row=first - 1, max_row=last)
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
            ws.add_chart(ch, anchor)
        elif kind == "kda":
            first, last, cols = pos["Key drivers"]
            _scatter(ws, anchor, first, last, cols.index("performance_z") + 1,
                     cols.index("importance_z") + 1, cols.index("label") + 1,
                     "Key driver analysis", "Performance (z)", "Importance (z)")
        elif kind == "ca":
            first, last, cols = pos["Coordinates"]
            _scatter(ws, anchor, first, last, cols.index("Dim 1") + 1, cols.index("Dim 2") + 1,
                     cols.index("point") + 1, "Correspondence map", "Dim 1", "Dim 2")
        elif kind == "elbow":
            first, last, cols = next(v for k, v in pos.items() if k.startswith("Elbow"))
            ch = LineChart()
            ch.title, ch.height, ch.width = "Elbow (WCSS)", 10, 16
            ch.add_data(Reference(ws, min_col=2, min_row=first - 1, max_row=last), titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
            ws.add_chart(ch, anchor)


def _sheet_name(name: str, used: set) -> str:
    """Tạo tên sheet Excel hợp lệ và không trùng.

    Thay ký tự cấm ``[]*?/\\:`` bằng ``_``, cắt 31 ký tự (rỗng → "Analysis");
    trùng (không phân biệt hoa/thường) → thêm hậu tố ``_2``, ``_3``...

    Parameters
    ----------
    name : str
        Tên mong muốn (field ``name`` của phân tích).
    used : set
        Tập tên đã dùng (chữ thường); được cập nhật thêm tên mới.

    Returns
    -------
    str
        Tên sheet.
    """
    base =re.sub(r"[\[\]\*\?/\\:]", "_", name)[:31] or "Analysis"
    n, k = base, 1
    while n.lower() in used:
        k += 1
        n = f"{base[:28]}_{k}"
    used.add(n.lower())
    return n


# ── main ──────────────────────────────────────────────────────────────────────

def run_analyses(df: pd.DataFrame, metadata: dict, config: list[dict], out_path: "str | Path",
                 data_dir: "str | Path | None" = None, datasets: "dict | None" = None,
                 lang: str = "vi") -> dict:
    """Chạy mọi phân tích trong *config* và ghi 1 file xlsx (sheet "Index" + 1 sheet mỗi phân tích).

    Hàm chính của module — ``Pipeline.run`` gọi khi có cấu hình analysis.
    Với mỗi phân tích: kiểm tra ``type``/``name``, chọn dataset (data chính
    hoặc dataset stack), lọc ``filter``, gắn ``weight`` (giống table), rồi chạy
    hàm ``_run_*`` tương ứng. Mọi phân tích được chạy xong rồi mới ghi file.

    Parameters
    ----------
    df : pd.DataFrame
        Rawdata (đã có biến phái sinh / FT đã code).
    metadata : dict
        Metadata tương ứng.
    config : list[dict]
        List phân tích (từ ``load_analysis_config``).
    out_path : str | Path
        Đường dẫn file xlsx đầu ra (thư mục cha được tạo nếu chưa có), VD
        ``vX/analysis.xlsx``.
    data_dir : str | Path | None, default None
        Thư mục ``data/`` (để đọc ``weights.csv`` khi dùng ``weight``).
    datasets : dict | None, default None
        Dataset stack từ derived.json: ``{name: (df, metadata)}``.
    lang : str, default "vi"
        Ngôn ngữ nhãn: ``"vi"`` hoặc ``"en"``.

    Returns
    -------
    dict
        ``{name: {"type", "blocks", "info", "cfg"}}`` cho mỗi phân tích.

    Raises
    ------
    AnalysisConfigError
        Khi ``type`` không hợp lệ, thiếu/trùng ``name``, ``dataset`` không tồn
        tại, hoặc lỗi riêng của từng loại phân tích.
    """
    from surveyflow.steps.table.table_generator import WEIGHT_COL
    from surveyflow.steps.table.table_step import _attach_weight

    datasets = datasets or {}
    results: dict = {}
    names: set = set()
    for i, a in enumerate(config, 1):
        t = a.get("type")
        where = f"analysis.json #{i} ({a.get('name', t)})"
        if t not in TYPES:
            raise AnalysisConfigError(f"{where}: 'type' must be one of {list(TYPES)}, got {t!r}")
        if not a.get("name"):
            raise AnalysisConfigError(f"{where}: 'name' is required")
        if a["name"] in names:
            raise AnalysisConfigError(f"{where}: duplicate name")
        names.add(a["name"])
        if a.get("dataset"):
            if a["dataset"] not in datasets:
                raise AnalysisConfigError(f"{where}: dataset '{a['dataset']}' not found "
                                          f"(define it with \"op\": \"stack\" in derived.json)")
            sdf, smd = datasets[a["dataset"]]
        else:
            sdf, smd = df, metadata
        dd = _Data(sdf, smd, lang)
        if a.get("filter"):
            mask = eval_filter(sdf, a["filter"], dd.q_meta, dd.col_map).fillna(False).astype(bool)
            sdf = sdf[mask]
            dd = _Data(sdf, smd, lang)
        w = None
        if a.get("weight"):
            sdf = _attach_weight(sdf, a["weight"], str(data_dir) if data_dir else None, where)
            dd = _Data(sdf, smd, lang)
            w = sdf[WEIGHT_COL]
        logger.info("%s: %s on %d respondent(s)", where, t, len(sdf))
        blocks, info = _RUNNERS[t](a, dd, w, where)
        results[a["name"]] = {"type": t, "blocks": blocks, "info": info, "cfg": a}

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    idx = wb.active
    idx.title = "Index"
    idx.cell(1, 1, "Analyses").font = _TITLE
    for j, h in enumerate(["Sheet", "Type", "Title", "n"], 1):
        c = idx.cell(3, j, h)
        c.font, c.fill = _BOLD, _HDR
    used = {"index"}
    for r, (name, res) in enumerate(results.items(), 4):
        sn = _sheet_name(name, used)
        ws = wb.create_sheet(sn)
        _write_analysis(ws, res["cfg"], res["blocks"], res["info"])
        c = idx.cell(r, 1, sn)
        c.hyperlink = f"#'{sn}'!A1"
        c.font = Font(color="0563C1", underline="single")
        idx.cell(r, 2, res["type"])
        idx.cell(r, 3, res["cfg"].get("title") or "")
        idx.cell(r, 4, res["info"].get("n"))
    for col, wdt in zip("ABCD", (24, 14, 50, 8)):
        idx.column_dimensions[col].width = wdt
    wb.save(out_path)
    logger.info("analysis → %s (%d analyses)", out_path, len(results))
    return results
