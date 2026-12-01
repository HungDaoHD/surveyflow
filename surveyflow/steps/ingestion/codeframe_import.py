"""Import a coder's codeframe workbook into Workflow C files.

Input — the codeframe .xlsx coders fill in by hand (same layout dpkits reads):

* ``<Q>-CODE`` sheets: row 2 = header with ``RESPONDENTID``, ``COLUMN NAME``,
  ``VERBATIM``, ``CODING`` (codes separated by ``\\``); one row per verbatim,
  several rows (e.g. ``Q5_Y1``, ``Q5_Y2``) per respondent are merged.
* ``<Q>`` sheets (the codelist): cell B1 = question text; row 3 = header with
  ``CODE``, ``LABEL VNI`` (optional ``LABEL ENG``, ``RECODE``, ``NOTES``);
  rows with ``RECODE`` filled are skipped; a row without ``CODE`` starts a
  net whose codes are the rows below it until the next net.
* ``RAWDATA`` / ``DATABASE`` / ``VERBATIM`` sheets are ignored.

Output (in ``data_dir``):

* ``ft_codelist_<Q>.json`` — ``{"question", "label", "codes": [{code, label}],
  "nets": [{label, codes}]}``
* ``ft_coded.csv`` — ``resp_id`` + ``<Q>_c<code>`` 0/1 columns, merged into an
  existing file (columns of the imported questions are replaced, others
  kept). Respondents absent from a question's sheet stay empty for it.

The pipeline then adds every coded question as an MA question ``<Q>_OE``.
"""
from __future__ import annotations

import argparse
import json
import logging
import re
from pathlib import Path

import pandas as pd

logger = logging.getLogger(__name__)

SKIP_SHEETS = {"RAWDATA", "DATABASE", "VERBATIM"}
NO_ANSWER = 99


def _norm_id(v) -> str:
    s = str(v).strip()
    return s[:-2] if re.fullmatch(r"-?\d+\.0", s) else s


def _code(v) -> "int | None":
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v).strip()
    if not s:
        return None
    try:
        f = float(s)
    except ValueError:
        return None
    return int(f) if f.is_integer() else None


def _header_frame(raw: pd.DataFrame, header_row: int) -> pd.DataFrame:
    cols = [str(c).strip().upper().replace("_", " ") if pd.notna(c) else f"_{i}"
            for i, c in enumerate(raw.iloc[header_row].tolist())]
    out = raw.iloc[header_row + 1:].copy()
    out.columns = cols
    return out.reset_index(drop=True)


def read_codeframe(xlsx_path: "str | Path") -> "dict[str, dict]":
    """{Q: {"label", "codes": {code: label}, "nets": [...], "coding": {resp_id: set(codes)}}}"""
    sheets = pd.read_excel(xlsx_path, sheet_name=None, header=None, dtype=object)
    out: dict[str, dict] = {}
    for name, raw in sheets.items():
        up = name.strip().upper()
        if up in SKIP_SHEETS or up.endswith("-CODE"):
            continue
        if raw.shape[0] < 3 or raw.shape[1] < 2:
            continue
        f = _header_frame(raw, 2)
        if "CODE" not in f.columns:
            continue
        lbl_col = next((c for c in ("LABEL VNI", "LABEL", "LABEL ENG") if c in f.columns), None)
        if lbl_col is None:
            raise ValueError(f"{xlsx_path} sheet '{name}': no 'LABEL VNI' column")
        if "RECODE" in f.columns:
            f = f[f["RECODE"].isna()]
        codes: dict[int, str] = {}
        nets: list[dict] = []
        for _, r in f.iterrows():
            c = _code(r["CODE"])
            lab = "" if pd.isna(r[lbl_col]) else str(r[lbl_col]).strip()
            if c is None:
                if lab:
                    nets.append({"label": lab, "codes": []})
                continue
            codes[c] = lab or f"Code {c}"
            if nets:
                nets[-1]["codes"].append(c)
        q_label = raw.iat[0, 1]
        out[name.strip()] = {"label": "" if pd.isna(q_label) else str(q_label).strip(),
                             "codes": codes, "nets": [n for n in nets if n["codes"]],
                             "coding": {}}

    for name, raw in sheets.items():
        if not name.strip().upper().endswith("-CODE"):
            continue
        q = name.strip()[:-5]
        if q not in out:
            raise ValueError(f"{xlsx_path}: sheet '{name}' has no codelist sheet '{q}'")
        f = _header_frame(raw, 1)
        if "RESPONDENTID" not in f.columns or "CODING" not in f.columns:
            raise ValueError(f"{xlsx_path} sheet '{name}': needs RESPONDENTID and CODING columns")
        coding = out[q]["coding"]
        for _, r in f.iterrows():
            if pd.isna(r["RESPONDENTID"]) or not str(r["RESPONDENTID"]).strip():
                continue
            rid = _norm_id(r["RESPONDENTID"])
            got = coding.setdefault(rid, set())
            txt = "" if pd.isna(r["CODING"]) else str(r["CODING"])
            for part in re.split(r"[\\/;,|]+", txt):
                c = _code(part)
                if c is not None:
                    got.add(c)
    return out


def import_codeframe(xlsx_path: "str | Path", data_dir: "str | Path") -> dict:
    """Write ft_codelist_<Q>.json + merge ft_coded.csv. Returns a summary."""
    data_dir = Path(data_dir)
    data_dir.mkdir(parents=True, exist_ok=True)
    cf = read_codeframe(xlsx_path)
    if not cf:
        raise ValueError(f"{xlsx_path}: no codelist sheet found")
    frames = []
    summary = {}
    for q, d in cf.items():
        if not d["coding"]:
            logger.warning("codeframe %s: no '%s-CODE' sheet / no coded rows — skipped", q, q)
            continue
        codes = dict(d["codes"])
        unknown = sorted({c for s in d["coding"].values() for c in s} - set(codes))
        for c in unknown:
            codes[c] = f"Code {c}"
        if unknown:
            logger.warning("codeframe %s: code(s) %s used but not in the codelist", q, unknown)
        blank = [rid for rid, s in d["coding"].items() if not s]
        if blank:
            codes.setdefault(NO_ANSWER, "No answer")
            for rid in blank:
                d["coding"][rid].add(NO_ANSWER)
        order = sorted(codes)
        rows = {rid: {f"{q}_c{c}": int(c in s) for c in order} for rid, s in d["coding"].items()}
        frames.append(pd.DataFrame.from_dict(rows, orient="index"))
        (data_dir / f"ft_codelist_{q}.json").write_text(json.dumps({
            "question": q, "label": d["label"],
            "codes": [{"code": c, "label": codes[c]} for c in order],
            "nets": d["nets"],
        }, ensure_ascii=False, indent=2), encoding="utf-8")
        summary[q] = {"respondents": len(rows), "codes": len(order), "unknown_codes": unknown}

    new = pd.concat(frames, axis=1)
    new.index.name = "resp_id"
    path = data_dir / "ft_coded.csv"
    if path.exists():
        old = pd.read_csv(path, dtype={"resp_id": str}, encoding="utf-8-sig").set_index("resp_id")
        prefixes = tuple(f"{q}_c" for q in summary)
        old = old[[c for c in old.columns if not c.startswith(prefixes)]]
        new = old.join(new, how="outer")
    new.reset_index().to_csv(path, index=False, encoding="utf-8-sig")
    logger.info("codeframe imported → %s (%s)", path, ", ".join(summary))
    return {"ft_coded_path": str(path), "questions": summary}


def main(argv: "list[str] | None" = None) -> None:
    ap = argparse.ArgumentParser(
        prog="surveyflow-codeframe",
        description="Import a coder codeframe .xlsx into ft_coded.csv + ft_codelist_<Q>.json")
    ap.add_argument("codeframe", help="codeframe .xlsx")
    ap.add_argument("--data-dir", required=True, help="output/SURVEY/data")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    res = import_codeframe(args.codeframe, args.data_dir)
    print(f"ft_coded.csv: {res['ft_coded_path']}")
    for q, s in res["questions"].items():
        print(f"  {q}: {s['respondents']} respondents, {s['codes']} codes"
              + (f", unknown codes {s['unknown_codes']}" if s["unknown_codes"] else ""))


if __name__ == "__main__":
    main()
