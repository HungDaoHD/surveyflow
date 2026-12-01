"""Lớp cơ sở cho các step của pipeline.

Mọi step (FetchStep, IngestionStep, TableStep, QualityStep, AppendixStep) kế thừa
``Step`` và giao tiếp với nhau qua 1 dict ``context`` dùng chung.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from typing import Any


class Step(ABC):
    """Lớp trừu tượng (abstract base class) cho mọi step của pipeline.

    Lớp con bắt buộc cài đặt ``run(context)``: đọc input từ ``context``, ghi
    output vào chính ``context`` rồi trả lại nó. ``Pipeline.run`` gọi lần lượt
    các step theo thứ tự Ingestion → Quality → Table → Appendix.
    """

    @abstractmethod
    def run(self, context: dict[str, Any]) -> dict[str, Any]:
        """Thực thi step.

        Lớp con phải override; ``Pipeline.run`` (hoặc người dùng gọi tay) truyền
        vào context hiện tại và nhận lại context đã cập nhật.

        Parameters
        ----------
        context : dict[str, Any]
            Context dùng chung của pipeline. Step đọc input từ dict này và ghi
            output vào chính dict này (key cụ thể tuỳ từng step).

        Returns
        -------
        dict[str, Any]
            Context sau khi step chạy xong.
        """
        ...

    def __repr__(self) -> str:
        """Trả về chuỗi biểu diễn dạng ``TênClass()``, dùng khi log/debug.

        Returns
        -------
        str
            Tên class kèm ``()``, VD ``"TableStep()"``.
        """
        return f"{self.__class__.__name__}()"
