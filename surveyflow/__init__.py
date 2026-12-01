"""SurveyFlow – pipeline xử lý dữ liệu khảo sát QMe (rawdata.csv + metadata.json + datatable.xlsx).

Export các API công khai chính: ``Pipeline``, ``PipelineConfig``, ``QMeClient`` và các
step ``FetchStep``, ``IngestionStep``, ``TableStep``, ``QualityStep``, ``AppendixStep``;
kèm ``__version__`` của package.
"""

from surveyflow.core.config import PipelineConfig
from surveyflow.pipeline import Pipeline
from surveyflow.steps.fetch.client import QMeClient
from surveyflow.steps.fetch.fetch_step import FetchStep
from surveyflow.steps.ingestion.ingestion_step import IngestionStep
from surveyflow.steps.table.table_step import TableStep
from surveyflow.steps.quality.quality_step import QualityStep
from surveyflow.steps.appendix.appendix_step import AppendixStep

__all__ = ["Pipeline", "PipelineConfig", "QMeClient", "FetchStep", "IngestionStep", "TableStep", "QualityStep", "AppendixStep"]
__version__ = "0.10.0"
