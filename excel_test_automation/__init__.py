"""Quail Test Automation Framework."""

from excel_test_automation.config import FrameworkConfig
from excel_test_automation.excel_reader import ParameterRow, read_parameters
from excel_test_automation.value_mapper import (
    CommitmentCategoryMapper,
    MapperRegistry,
    PreferencePayload,
    TargetCoverageMapper,
    TermPreferenceMapper,
    UsageProfileMapper,
)
from excel_test_automation.http_executor import RequestResult, execute_put
from excel_test_automation.runner import RowResult, run

__all__ = [
    "FrameworkConfig",
    "ParameterRow",
    "read_parameters",
    "PreferencePayload",
    "MapperRegistry",
    "TargetCoverageMapper",
    "TermPreferenceMapper",
    "CommitmentCategoryMapper",
    "UsageProfileMapper",
    "RequestResult",
    "execute_put",
    "RowResult",
    "run",
]
