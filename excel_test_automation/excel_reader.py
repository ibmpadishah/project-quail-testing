"""Excel reader module for reading test parameters from a workbook."""

import os
from dataclasses import dataclass
from typing import Any

from openpyxl import load_workbook

from excel_test_automation.config import FrameworkConfig


@dataclass
class ParameterRow:
    """Represents a single row of test parameters."""

    row_number: int
    col_b: Any
    col_c: Any
    col_d: Any
    col_e: Any


def read_parameters(config: FrameworkConfig) -> list[ParameterRow]:
    """Read test parameters from the Excel workbook."""
    if not os.path.exists(config.workbook_path):
        raise FileNotFoundError(f"Workbook file not found: {config.workbook_path}")

    try:
        wb = load_workbook(config.workbook_path, read_only=True, data_only=True)
    except PermissionError:
        raise PermissionError(f"Cannot open workbook: {config.workbook_path}")
    except Exception as e:
        raise Exception(f"Cannot open workbook: {config.workbook_path}. Reason: {e}")

    if config.sheet_name not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Sheet not found: {config.sheet_name}")

    ws = wb[config.sheet_name]
    rows: list[ParameterRow] = []

    for i in range(1000):
        row_num = config.start_row + i
        col_b = ws.cell(row=row_num, column=2).value

        if col_b is None or (isinstance(col_b, str) and not col_b.strip()):
            break

        col_c = ws.cell(row=row_num, column=3).value
        col_d = ws.cell(row=row_num, column=4).value
        col_e = ws.cell(row=row_num, column=5).value

        if isinstance(col_c, str) and not col_c.strip():
            col_c = None
        if isinstance(col_d, str) and not col_d.strip():
            col_d = None
        if isinstance(col_e, str) and not col_e.strip():
            col_e = None

        rows.append(ParameterRow(row_number=row_num, col_b=col_b, col_c=col_c, col_d=col_d, col_e=col_e))

    wb.close()
    return rows
