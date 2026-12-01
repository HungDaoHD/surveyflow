"""Bước ingestion của surveyflow: đọc dữ liệu thô từ QMe (definition + export CSV
hoặc row pages) và sinh ra ``rawdata.csv`` + ``metadata.json``.
Chỉ export ``IngestionStep`` để Pipeline sử dụng."""

from surveyflow.steps.ingestion.ingestion_step import IngestionStep

__all__ = ["IngestionStep"]
