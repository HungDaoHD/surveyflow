"""Hàm tiện ích đọc/ghi file (CSV, JSON) dùng chung trong SurveyFlow."""

from __future__ import annotations

import json
from pathlib import Path


def save_csv(df, path: str | Path) -> None:
    """Ghi 1 pandas DataFrame ra file CSV (UTF-8 có BOM để Excel mở đúng tiếng Việt).

    Không ghi cột index.

    Parameters
    ----------
    df : pandas.DataFrame
        Dữ liệu cần ghi.
    path : str | Path
        Đường dẫn file CSV đích (ghi đè nếu đã tồn tại).

    Returns
    -------
    None
    """
    df.to_csv(path, index=False, encoding="utf-8-sig")


def save_json(data: dict, path: str | Path) -> None:
    """Ghi 1 dict ra file JSON dạng dễ đọc (UTF-8, indent 2, giữ nguyên ký tự Unicode).

    Dùng để lưu metadata.json, definition.json, quality_report.json...

    Parameters
    ----------
    data : dict
        Dữ liệu cần ghi (bất kỳ object JSON-serializable nào).
    path : str | Path
        Đường dẫn file JSON đích (ghi đè nếu đã tồn tại).

    Returns
    -------
    None
    """
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_json(path: str | Path) -> dict:
    """Đọc 1 file JSON (UTF-8) và trả về object đã parse.

    Parameters
    ----------
    path : str | Path
        Đường dẫn file JSON.

    Returns
    -------
    dict
        Nội dung file đã parse (thường là dict).

    Raises
    ------
    FileNotFoundError
        Nếu file không tồn tại.
    json.JSONDecodeError
        Nếu nội dung không phải JSON hợp lệ.
    """
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def load_csv(path: str | Path):
    """Đọc 1 file CSV vào pandas DataFrame, mọi cột kiểu chuỗi, ô trống thành ``""``.

    Đọc với encoding ``utf-8-sig`` (bỏ BOM nếu có), ``dtype=str`` và ``fillna("")``.

    Parameters
    ----------
    path : str | Path
        Đường dẫn file CSV.

    Returns
    -------
    pandas.DataFrame
        Dữ liệu đọc được, mọi giá trị là ``str``.
    """
    import pandas as pd
    return pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
