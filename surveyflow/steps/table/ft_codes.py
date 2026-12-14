"""Mã hoá verbatim câu FT (free-text) để net / combine trong bảng.

Mỗi verbatim (sau chuẩn hoá) được gán 1 code số ổn định, lưu trong stub entry
``"ft_codes": [{"code": 1, "text": "Ngon"}, ...]``. Nhờ đó câu FT dùng được
group ``"choices"`` giống câu SA (``{"label", "codes", "type"}``).

Thuật toán phải GIỐNG HỆT bản JS trong editor của apdp (``ftMergeCodes`` trong
``app/static/editor.html``) để preview và export ra cùng số / cùng thứ tự:

- Chuẩn hoá hiển thị: Unicode NFC → gộp khoảng trắng liên tiếp thành 1 → bỏ
  khoảng trắng + dấu câu/ký hiệu (Unicode P*, S*) ở 2 đầu (bỏ xong rỗng thì giữ
  nguyên). Key so khớp = dạng hiển thị viết thường, bỏ HẾT khoảng trắng, nên
  verbatim chỉ khác hoa/thường/khoảng trắng ("Red bull" = "Redbull") là 1.
- Code đã lưu trong ``ft_codes`` giữ nguyên (kể cả khi data không còn). Nhiều
  code đã lưu cùng key (lưu theo quy tắc cũ) → giữ code đầu, các code sau thành
  ``aliases`` của nó; group tham chiếu code alias được đổi sang code giữ lại.
- Verbatim mới → code ``max + 1 ...``, xếp theo tần suất giảm dần, hoà thì theo
  key (so sánh code point). Text hiển thị = biến thể gặp nhiều nhất (hoà → gặp
  trước).
"""
from __future__ import annotations

import re
import unicodedata
from typing import Iterable

import pandas as pd

_WS_RE = re.compile(r"\s+")


def norm_text(v: object) -> str:
    """Dạng hiển thị đã chuẩn hoá của 1 ô FT ("" nếu rỗng / NaN)."""
    if v is None:
        return ""
    if isinstance(v, float) and v != v:  # NaN
        return ""
    s = unicodedata.normalize("NFC", str(v))
    s = _WS_RE.sub(" ", s).strip()
    if s.lower() == "nan":
        return ""
    # Bỏ dấu câu / ký hiệu (Unicode P*, S*) và khoảng trắng ở 2 đầu: "Oreo |" = "Oreo".
    # Nếu bỏ xong rỗng (VD "-", "...") thì giữ nguyên để không làm rơi khỏi base.
    i, j = 0, len(s)
    while i < j and _is_edge(s[i]):
        i += 1
    while j > i and _is_edge(s[j - 1]):
        j -= 1
    return s[i:j] or s


def _is_edge(ch: str) -> bool:
    """Ký tự bị cắt ở 2 đầu verbatim: dấu câu, ký hiệu, khoảng trắng."""
    return ch.isspace() or unicodedata.category(ch)[0] in "PS"


def _key(t: str) -> str:
    """Key từ dạng hiển thị đã chuẩn hoá: viết thường, bỏ hết khoảng trắng."""
    return _WS_RE.sub("", t.lower())


def norm_key(v: object) -> str:
    """Key so khớp verbatim: :func:`norm_text` viết thường, bỏ hết khoảng trắng."""
    return _key(norm_text(v))


def merge_ft_codes(values: Iterable, saved: "list[dict] | None" = None) -> list[dict]:
    """Hợp nhất verbatim trong *values* với codeframe đã lưu *saved*.

    Parameters
    ----------
    values : Iterable
        Các ô của cột FT (toàn bộ respondent của bảng).
    saved : list[dict] | None
        ``ft_codes`` của stub entry: ``[{"code": int, "text": str}, ...]``.

    Returns
    -------
    list[dict]
        ``[{"code", "text", "key", "count", "is_new"[, "aliases"]}]`` — code đã
        lưu trước (theo thứ tự lưu), verbatim mới nối sau.
    """
    counts: dict[str, int] = {}
    variants: dict[str, dict[str, int]] = {}
    for v in values:
        t = norm_text(v)
        if not t:
            continue
        k = _key(t)
        counts[k] = counts.get(k, 0) + 1
        vd = variants.setdefault(k, {})
        vd[t] = vd.get(t, 0) + 1   # dict giữ thứ tự gặp đầu tiên

    out: list[dict] = []
    used_keys: set[str] = set()
    used_codes: set[int] = set()
    for e in saved or []:
        try:
            code = int(e.get("code"))
        except (TypeError, ValueError):
            continue
        text = norm_text(e.get("text", ""))
        key = _key(text)
        if not key or code in used_codes:
            continue
        used_codes.add(code)
        if key in used_keys:   # same key as an earlier saved code → alias of it
            next(o for o in out if o["key"] == key).setdefault("aliases", []).append(code)
            continue
        used_keys.add(key)
        out.append({"code": code, "text": text, "key": key,
                    "count": counts.get(key, 0), "is_new": False})

    max_code = max(used_codes, default=0)
    new_keys = sorted((k for k in counts if k not in used_keys),
                      key=lambda k: (-counts[k], k))
    for k in new_keys:
        vd = variants[k]
        best = max(vd.values())
        text = next(t for t, c in vd.items() if c == best)
        max_code += 1
        out.append({"code": max_code, "text": text, "key": k,
                    "count": counts[k], "is_new": True})
    return out


def ft_code_series(series: pd.Series, merged: list[dict]) -> pd.Series:
    """Đổi cột text FT thành cột code (float, NaN khi rỗng / không khớp)."""
    kmap = {e["key"]: float(e["code"]) for e in merged}
    return series.map(lambda v: kmap.get(norm_key(v), float("nan"))).astype(float)


def ft_alias_map(merged: list[dict]) -> dict[str, str]:
    """``{code alias: code giữ lại}`` (chuỗi) từ field ``aliases`` của *merged*."""
    return {str(a): str(e["code"]) for e in merged for a in e.get("aliases", [])}


def ft_render_plan(choices_cfg: "list[dict] | None", merged: list[dict]) -> list[tuple]:
    """Thứ tự dòng hiển thị cho 1 câu FT.

    - Duyệt ``choices`` theo thứ tự lưu: entry ``{"code"}`` → dòng verbatim;
      entry ``{"codes"}`` → dòng group (``type`` mặc định ``"netted"`` như editor).
    - Verbatim nằm trong 1 group (không ẩn) KHÔNG hiện riêng nữa: netted hiện
      dưới group, combine thì gộp hẳn vào group.
    - Verbatim chưa được nhắc trong ``choices`` (thường là verbatim mới) nối ở
      CUỐI, theo thứ tự của *merged*.
    - Verbatim không có respondent nào (count 0) và entry ``hidden`` bị bỏ.

    Returns
    -------
    list[tuple]
        ``("code", "3")`` hoặc ``("group", label, ["1", "4"], type)``.
    """
    amap = ft_alias_map(merged)
    cfg = []
    for e in choices_cfg or []:
        if isinstance(e.get("codes"), list):
            e = {**e, "codes": list(dict.fromkeys(amap.get(str(c), str(c)) for c in e["codes"]))}
        elif "code" in e:
            e = {**e, "code": amap.get(str(e["code"]), str(e["code"]))}
        cfg.append(e)
    avail = [str(e["code"]) for e in merged if e["count"] > 0]
    avail_set = set(avail)
    hidden = {str(e["code"]) for e in cfg if "code" in e and e.get("hidden")}
    grouped: set[str] = set()
    for e in cfg:
        if isinstance(e.get("codes"), list) and not e.get("hidden"):
            grouped.update(str(c) for c in e["codes"])

    plan: list[tuple] = []
    emitted: set[str] = set()
    for e in cfg:
        if e.get("hidden"):
            continue
        if isinstance(e.get("codes"), list):
            gc = [str(c) for c in e["codes"] if str(c) in avail_set]
            if gc:
                plan.append(("group", e.get("label", ""), gc, e.get("type") or "netted"))
        elif "code" in e:
            c = str(e["code"])
            if c in avail_set and c not in grouped and c not in emitted:
                plan.append(("code", c))
                emitted.add(c)
    for c in avail:
        if c not in emitted and c not in grouped and c not in hidden:
            plan.append(("code", c))
            emitted.add(c)
    return plan


def other_key_codes(key) -> list[str]:
    """Key của ``other_ft`` → danh sách code Other (chuỗi, tăng dần, không trùng).

    ``"13"`` → ``["13"]``; ``"2,3,10"`` → ``["2", "3", "10"]``. Key lỗi → ``[]``.
    """
    out: set[int] = set()
    for part in str(key).split(","):
        part = part.strip()
        if not part.isdigit():
            return []
        out.add(int(part))
    return [str(c) for c in sorted(out)]


def other_pool_values(texts: list) -> list:
    """Gộp nhiều cột text Other (cùng index, theo thứ tự code) thành list giá trị để merge.

    Mỗi respondent: duyệt các cột theo thứ tự, lấy :func:`norm_text`, bỏ ô rỗng và
    verbatim đã gặp ở cột trước (so theo key) → 1 respondent chỉ đếm 1 lần cho
    mỗi verbatim. 1 cột → giống hệt các ô của cột đó.
    """
    if not texts:
        return []
    out: list = []
    for row in zip(*[list(t) for t in texts]):
        seen: set[str] = set()
        for v in row:
            t = norm_text(v)
            k = _key(t)
            if t and k not in seen:
                seen.add(k)
                out.append(t)
    return out
