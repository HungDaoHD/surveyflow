"""Step kiểm tra chất lượng data — kiểm show_condition và contradiction_settings.

Định nghĩa ``QualityStep``: với mỗi respondent trong rawdata, đối chiếu câu trả lời với
điều kiện hiển thị (show_condition) và luật mâu thuẫn (contradiction_settings) trong
metadata, rồi ghi ``quality/quality_report.json`` + ``quality/flagged_profiles.csv``.
Logic đánh giá điều kiện nằm ở ``surveyflow.steps.quality.checker``.
"""
from __future__ import annotations

import json
import logging
from collections import Counter
from pathlib import Path
from typing import Any

import pandas as pd

from surveyflow.core.base import Step
from surveyflow.steps.quality.checker import (
    build_label_to_q,
    describe_condition,
    describe_trigger,
    eval_condition_vec,
    has_answer_vec,
)

logger = logging.getLogger(__name__)

_PROFILE_ID_COL = "profile_id"


class QualityStep(Step):
    """Kiểm tra show_condition và contradiction_settings cho từng respondent.

    ``Pipeline.run`` gọi step này ngay sau ingestion khi
    ``PipelineConfig.run_quality=True`` (CLI: ``--run-quality``). Output ghi vào
    ``{thư mục survey}/quality/`` (không nằm trong thư mục version).

    Các loại vi phạm (``type``) được ghi nhận:

    - ``extraneous``: có trả lời nhưng show_condition KHÔNG thoả.
    - ``routed_missing``: show_condition thoả nhưng không có câu trả lời.
    - ``contradiction``: luật trong contradiction_settings bị kích hoạt.
    - ``missing``: câu luôn hiển thị (show_condition = null), thuộc loại theo dõi
      được (SA, MA, Matrix_SA, Matrix_MA, Matrix_NUM, ranking) và có
      ``rawdata_columns``, nhưng không có câu trả lời.

    Context inputs (key đọc)
    ------------------------
    rawdata         : pd.DataFrame
        Dữ liệu respondent (cột ``profile_id`` làm ID, không có thì dùng cột đầu tiên).
    metadata        : dict
        metadata.json đã parse (dùng ``questions`` và ``survey_id``).
    base_output_dir : str
        Thư mục survey gốc (``quality/`` được tạo bên trong). Không có thì dùng
        ``output_dir``, cuối cùng là ``"."``.

    Context outputs (key ghi)
    -------------------------
    quality_report      : dict
        Báo cáo đầy đủ: ``survey_id``, ``total_respondents``, ``questions_checked``,
        ``summary`` (``flagged_count``, ``missing``, ``routed_missing``,
        ``extraneous``, ``contradiction``) và danh sách ``violations``.
    quality_dir         : str
        Đường dẫn thư mục ``quality/``.
    quality_report_path : str
        Đường dẫn ``quality/quality_report.json``.
    quality_csv_path    : str
        Đường dẫn ``quality/flagged_profiles.csv`` (mỗi dòng 1 vi phạm).
    """

    def run(self, context: dict[str, Any]) -> dict[str, Any]:
        """Chạy kiểm tra chất lượng, ghi báo cáo JSON + CSV và cập nhật context.

        Lỗi khi đánh giá điều kiện của 1 câu chỉ được log warning (câu đó bị bỏ qua),
        không làm dừng step.

        Parameters
        ----------
        context : dict[str, Any]
            Context của pipeline; đọc ``rawdata``, ``metadata``, ``base_output_dir``
            (hoặc ``output_dir``); ghi ``quality_report``, ``quality_dir``,
            ``quality_report_path``, ``quality_csv_path``.

        Returns
        -------
        dict[str, Any]
            Context đã thêm 4 key output nêu trên.

        Raises
        ------
        KeyError
            Khi context thiếu ``rawdata`` hoặc ``metadata``.
        """
        df       = context["rawdata"]
        metadata = context["metadata"]

        # Quality output goes to base_dir/quality/ (not versioned subfolder)
        base_dir    = Path(context.get("base_output_dir") or context.get("output_dir", "."))
        quality_dir = base_dir / "quality"
        quality_dir.mkdir(parents=True, exist_ok=True)

        questions  = metadata.get("questions", {})
        label_to_q = build_label_to_q(questions)

        # Identify profile-ID column
        pid_col = _PROFILE_ID_COL if _PROFILE_ID_COL in df.columns else df.columns[0]

        # Answer types that are trackable in rawdata (have columns to check)
        _TRACKABLE_TYPES = {"SA", "MA", "Matrix_SA", "Matrix_MA", "Matrix_NUM", "ranking"}

        violations: list[dict] = []
        n_sc      = 0   # questions with show_condition
        n_cs      = 0   # questions with contradiction_settings
        n_always  = 0   # questions always shown (show_condition = null)

        for qid_str, q_meta in questions.items():
            label = q_meta.get("label", qid_str)
            sc    = q_meta.get("show_condition")
            cs    = q_meta.get("contradiction_settings")

            # ── show_condition ─────────────────────────────────────────────
            if sc:
                n_sc += 1
                try:
                    should_see = eval_condition_vec(sc, df, label_to_q)
                    has_ans    = has_answer_vec(q_meta, df)
                    cond_str   = describe_condition(sc)

                    # Extraneous: answered but show_condition NOT met
                    extra_mask = (~should_see) & has_ans
                    for idx in df.index[extra_mask]:
                        pid = df.at[idx, pid_col]
                        violations.append({
                            "profile_id":        str(pid),
                            "type":              "extraneous",
                            "question":          label,
                            "detail":            "answered but condition not met",
                            "condition_eval":    cond_str,
                            "condition_trigger": "",
                        })

                    # Routed missing: show_condition met but no answer
                    missing_mask = should_see & (~has_ans)
                    for idx in df.index[missing_mask]:
                        pid     = df.at[idx, pid_col]
                        row_df  = df.loc[[idx]]
                        try:
                            trigger = describe_trigger(sc, row_df, label_to_q)
                        except Exception:
                            trigger = ""
                        violations.append({
                            "profile_id":        str(pid),
                            "type":              "routed_missing",
                            "question":          label,
                            "detail":            "condition met but no answer recorded",
                            "condition_eval":    cond_str,
                            "condition_trigger": trigger,
                        })

                except Exception as exc:
                    logger.warning("show_condition eval error — %s: %s", label, exc)

            # ── contradiction_settings ─────────────────────────────────────
            if cs and cs.get("rules"):
                n_cs += 1
                try:
                    triggered  = eval_condition_vec(cs["rules"], df, label_to_q)
                    cond_str   = describe_condition(cs["rules"])

                    for idx in df.index[triggered]:
                        pid    = df.at[idx, pid_col]
                        row_df = df.loc[[idx]]
                        try:
                            trigger = describe_trigger(cs["rules"], row_df, label_to_q)
                        except Exception:
                            trigger = ""
                        violations.append({
                            "profile_id":        str(pid),
                            "type":              "contradiction",
                            "question":          label,
                            "detail":            "contradiction rule triggered",
                            "condition_eval":    cond_str,
                            "condition_trigger": trigger,
                        })

                except Exception as exc:
                    logger.warning("contradiction eval error — %s: %s", label, exc)

            # ── always shown (show_condition = null) — check missing data ──
            # sc is None means the question is always displayed to respondents.
            # Flag any respondent who has no answer for a trackable question.
            if sc is None and q_meta.get("answer_type") in _TRACKABLE_TYPES:
                raw_cols = q_meta.get("rawdata_columns") or []
                if not raw_cols:
                    continue  # no rawdata columns → not trackable, skip
                n_always += 1
                try:
                    has_ans      = has_answer_vec(q_meta, df)
                    missing_mask = ~has_ans
                    mandatory    = q_meta.get("mandatory", False)
                    for idx in df.index[missing_mask]:
                        pid = df.at[idx, pid_col]
                        violations.append({
                            "profile_id":        str(pid),
                            "type":              "missing",
                            "question":          label,
                            "detail":            (
                                "mandatory question has no answer"
                                if mandatory
                                else "optional question has no answer"
                            ),
                            "condition_eval":    "always shown (no condition)",
                            "condition_trigger": "",
                        })
                except Exception as exc:
                    logger.warning("always_shown check error — %s: %s", label, exc)

        # ── Assemble report ────────────────────────────────────────────────
        flagged_ids  = {v["profile_id"] for v in violations}
        type_counts  = Counter(v["type"] for v in violations)

        report: dict = {
            "survey_id":         metadata.get("survey_id"),
            "total_respondents": len(df),
            "questions_checked": {
                "show_condition":         n_sc,
                "contradiction_settings": n_cs,
                "always_shown":           n_always,
            },
            "summary": {
                "flagged_count":  len(flagged_ids),
                "missing":        type_counts.get("missing", 0),
                "routed_missing": type_counts.get("routed_missing", 0),
                "extraneous":     type_counts.get("extraneous", 0),
                "contradiction":  type_counts.get("contradiction", 0),
            },
            "violations": violations,
        }

        report_path = quality_dir / "quality_report.json"
        report_path.write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        # ── CSV flat file ──────────────────────────────────────────────────
        csv_path = quality_dir / "flagged_profiles.csv"
        cols = ["profile_id", "type", "question", "detail", "condition_eval", "condition_trigger"]
        vdf  = pd.DataFrame(violations, columns=cols) if violations else pd.DataFrame(columns=cols)
        vdf.to_csv(csv_path, index=False, encoding="utf-8-sig")

        logger.info(
            "Quality check done — %d violation(s) across %d respondent(s)  →  %s",
            len(violations), len(flagged_ids), quality_dir,
        )

        context["quality_report"]       = report
        context["quality_dir"]          = str(quality_dir)
        context["quality_report_path"]  = str(report_path)
        context["quality_csv_path"]     = str(csv_path)
        return context
