"""AppendixStep: chart_data.json → slides.pptx.

Step cuối (tuỳ chọn) của pipeline: dựng bộ slide biểu đồ PowerPoint (appendix) từ
chart_data.json do TableStep sinh ra, bằng hàm ``generate`` trong
``surveyflow.steps.appendix.generate_pptx``.
"""
from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

from surveyflow.core.base import Step

logger = logging.getLogger(__name__)


class AppendixStep(Step):
    """Sinh appendix biểu đồ PowerPoint (slides.pptx) từ chart_data.json.

    ``Pipeline.run`` gọi step này khi ``PipelineConfig.run_appendix=True`` và context đã
    có ``chart_data_path``. Format/logo/table nào được render do chính chart_data.json
    quyết định (``is_appendix``, ``appendix_format``, ``appendix_logo``).

    Reads (key đọc từ context)
    --------------------------
    context["chart_data_path"] : str
        Đường dẫn chart_data.json do ``TableStep.render_chart_data()`` ghi ra.
        slides.pptx được ghi cùng thư mục với file này (cạnh datatable.xlsx, VD
        ``output/VN8947/v1/``). Lưu ý: step không đọc ``context["output_dir"]``.

    Writes (key ghi vào context)
    ----------------------------
    context["slides_path"] : str
        Đường dẫn file slides.pptx đã sinh (``{thư mục chart_data.json}/slides.pptx``;
        tuyệt đối hay tương đối tuỳ ``chart_data_path``).
    """

    def run(self, context: dict[str, Any]) -> dict[str, Any]:
        """Tạo slides.pptx từ ``context["chart_data_path"]`` và ghi ``slides_path``.

        Parameters
        ----------
        context : dict[str, Any]
            Context của pipeline; đọc ``chart_data_path``, ghi ``slides_path``.

        Returns
        -------
        dict[str, Any]
            Context đã thêm ``slides_path``.

        Raises
        ------
        RuntimeError
            Context không có ``chart_data_path`` (chưa chạy ``render_chart_data``).
        FileNotFoundError
            File chart_data.json không tồn tại.
        ImportError
            Không import được module sinh pptx (thiếu ``python-pptx``).
        """
        chart_data_path = context.get("chart_data_path")
        if not chart_data_path:
            raise RuntimeError(
                "AppendixStep requires chart_data_path in context. "
                "Run TableStep.render_chart_data() first."
            )
        if not Path(chart_data_path).exists():
            raise FileNotFoundError(f"chart_data.json not found: {chart_data_path}")

        slides_path = str(Path(chart_data_path).parent / "slides.pptx")

        logger.info("AppendixStep: generating slides -> %s", slides_path)
        try:
            from surveyflow.steps.appendix.generate_pptx import generate
        except ImportError:
            raise ImportError(
                "python-pptx is required for AppendixStep. "
                "Install it with: pip install python-pptx"
            )

        generate(chart_data_path, slides_path)
        context["slides_path"] = slides_path
        logger.info("slides.pptx -> %s", slides_path)
        return context
