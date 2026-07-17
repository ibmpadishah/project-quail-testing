"""Test executor module — runs test APIs and quail scripts."""

import json
import logging
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import requests
import urllib3

from excel_test_automation.config import FrameworkConfig
from excel_test_automation.value_mapper import UsageProfileMapper

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

logger = logging.getLogger(__name__)

# Paths relative to this project
PROJECT_ROOT = Path(__file__).resolve().parent.parent
QUAIL_ALL_SCRIPT_PATH = str(PROJECT_ROOT / "scripts" / "quail-testing-all.py")
QUAIL_SCRIPT_PATH = str(PROJECT_ROOT / "scripts" / "quail-testing.py")

DEFAULT_HIBIKI_BASE = "https://hibiki-server.apps.papt.to"


@dataclass
class TestExecutionResult:
    api_success: bool
    api_status_code: Optional[int]
    api_error: Optional[str]
    script_success: bool
    script_error: Optional[str]


def _parse_dates_from_cell(date_range_str: str) -> tuple[str, str]:
    mapper = UsageProfileMapper()
    payload = mapper.map(date_range_str, "dummy")
    if payload is None:
        raise ValueError(f"Cannot parse date range: {date_range_str!r}")
    return payload.payload["startDate"], payload.payload["endDate"]


def _call_api(
    url: str, org_id: str, user_id: str, start_date: str, end_date: str,
    row_number: int, label: str, products: str = "cloud_sql, compute_engine",
    currency_code: str = "USD", locale: str = "en-US",
) -> tuple[bool, Optional[int], Optional[str], Optional[dict]]:
    headers = {"X-Cldy-Org-Id": org_id, "X-Cldy-User-Id": user_id, "Content-Type": "application/json"}
    payload = {"startDate": start_date, "endDate": end_date, "include": "associatedAccounts",
               "basis": "adjusted", "currencyCode": currency_code, "locale": locale,
               "recType": "target", "products": products}

    logger.info(f"Row {row_number}: Calling {label} API...")
    logger.info(f"  URL: {url}")
    logger.info(f"  startDate={start_date}, endDate={end_date}")

    try:
        response = requests.post(url, json=payload, headers=headers, timeout=180, verify=False)
    except requests.Timeout:
        return (False, None, f"{label} timed out after 180 seconds", None)
    except requests.ConnectionError as e:
        return (False, None, f"{label} connection error: {e}", None)

    if not (200 <= response.status_code < 300):
        return (False, response.status_code, f"HTTP {response.status_code}: {response.text[:200]}", None)

    return (True, response.status_code, None, response.json())





def _get_nested(data: dict, path: str):
    keys = path.split(".")
    cursor = data
    for key in keys:
        if not isinstance(cursor, dict) or key not in cursor:
            return None
        cursor = cursor[key]
    return cursor


def _write_coverage_rates_to_excel(response_data: dict, excel_path: str, sheet_name: str, row_number: int, start_row: int) -> None:
    from openpyxl.utils import get_column_letter
    from excel_test_automation.safe_write import locked_excel

    col_index = 2 + (row_number - start_row)
    col_letter = get_column_letter(col_index)

    agg = _get_nested(response_data, "result.aggregates.currentCoverageRate")
    compute = _get_nested(response_data, "result.products.compute_engine.aggregates.currentCoverageRate")
    cloud = _get_nested(response_data, "result.products.cloud_sql.aggregates.currentCoverageRate")

    logger.info(f"Row {row_number}: Writing coverage rates to column {col_letter}")

    with locked_excel(excel_path) as wb:
        ws = wb[sheet_name]
        ws[f"{col_letter}10"] = agg
        ws[f"{col_letter}11"] = compute
        ws[f"{col_letter}14"] = cloud


def _write_single_coverage_rate(response_data: dict, excel_path: str, sheet_name: str, row_number: int, start_row: int, target_row: int, json_path: str, label: str) -> None:
    from openpyxl.utils import get_column_letter
    from excel_test_automation.safe_write import locked_excel

    col_index = 2 + (row_number - start_row)
    col_letter = get_column_letter(col_index)
    value = _get_nested(response_data, json_path)
    cell_ref = f"{col_letter}{target_row}"

    logger.info(f"Row {row_number}: Writing {label} coverage rate to {cell_ref} = {value}")

    with locked_excel(excel_path) as wb:
        ws = wb[sheet_name]
        ws[cell_ref] = value


def _run_quail_script(script_path: str, excel_path: str, sheet_name: str, start_cell: str, row_number: int, label: str, response_data: dict) -> tuple[bool, Optional[str]]:
    """Run a quail script, feeding the API response JSON via stdin instead of a shared file."""
    wrapper_code = f'''
import sys, re, json
sys.path.insert(0, "{PROJECT_ROOT}")

# Read the response JSON directly from stdin (no shared file)
_response_json = sys.stdin.read()

script_path = "{script_path}"
with open(script_path, "r") as f:
    script_content = f.read()

script_content = re.sub(r'EXCEL_FILE_PATH = ".*?"', 'EXCEL_FILE_PATH = "{excel_path}"', script_content)
script_content = re.sub(r'START_CELL = ".*?"', 'START_CELL = "{start_cell}"', script_content)
script_content = re.sub(r'SHEET_NAME:.*?=.*?".*?"', 'SHEET_NAME: Optional[str] = "{sheet_name}"', script_content)

# Replace validate_paths to skip JSON file existence check
script_content = re.sub(
    r'def validate_paths\\(json_path.*?\\n(?:.*?\\n)*?(?=\\ndef |\\n#)',
    'def validate_paths(json_path, excel_path):\\n'
    '    import os\\n'
    '    if not os.path.exists(excel_path):\\n'
    '        raise FileNotFoundError(f"Excel file not found: {{excel_path}}")\\n'
    '    if not excel_path.lower().endswith(".xlsx"):\\n'
    '        raise ValueError("Only .xlsx workbooks are supported.")\\n\\n',
    script_content,
)

# Replace the file-reading block in main() to use the JSON from stdin
script_content = re.sub(
    r'with open\\(JSON_FILE_PATH.*?\\n\\s+data = json\\.load\\(f\\)',
    'data = json.loads(_response_json)',
    script_content,
)

exec(compile(script_content, script_path, "exec"))
'''

    logger.info(f"Row {row_number}: Running {label} (START_CELL={start_cell})")

    try:
        json_input = json.dumps(response_data, ensure_ascii=False)
        result = subprocess.run(["python", "-c", wrapper_code], cwd=str(PROJECT_ROOT),
                                capture_output=True, text=True, timeout=120,
                                input=json_input)
        if result.returncode == 0:
            logger.info(f"Row {row_number}: {label} completed successfully")
            if result.stdout.strip():
                logger.info(f"  Output: {result.stdout.strip()}")
            return (True, None)
        else:
            error = result.stderr.strip() or result.stdout.strip()
            logger.error(f"Row {row_number}: {label} failed: {error[:300]}")
            return (False, error[:500])
    except subprocess.TimeoutExpired:
        return (False, "Script timed out after 120 seconds")
    except Exception as e:
        return (False, str(e))


def run_test(config: FrameworkConfig, org_id: str, user_id: str, date_range_str: str, row_number: int) -> TestExecutionResult:
    try:
        start_date, end_date = _parse_dates_from_cell(date_range_str)
    except ValueError as e:
        return TestExecutionResult(False, None, str(e), False, "Skipped")

    base = (config.hibiki_base_url or DEFAULT_HIBIKI_BASE).rstrip("/")
    url = f"{base}/v1/plan/reservations/gcp/recommendations/all?viewId=0"
    success, status_code, error, response_data = _call_api(url, org_id, user_id, start_date, end_date, row_number, "target-all",
                                                           currency_code=config.currency_code, locale=config.locale)

    if not success:
        return TestExecutionResult(False, status_code, error, False, "Skipped due to API failure")

    _write_coverage_rates_to_excel(response_data, config.workbook_path, config.sheet_name, row_number, config.start_row)

    script_ok, script_err = _run_quail_script(QUAIL_ALL_SCRIPT_PATH, config.workbook_path, config.sheet_name, f"F{row_number}", row_number, "quail-testing-all.py", response_data)
    return TestExecutionResult(True, status_code, None, script_ok, script_err)


def run_test_rcud(config: FrameworkConfig, org_id: str, user_id: str, date_range_str: str, row_number: int) -> TestExecutionResult:
    try:
        start_date, end_date = _parse_dates_from_cell(date_range_str)
    except ValueError as e:
        return TestExecutionResult(False, None, str(e), False, "Skipped")

    base = (config.hibiki_base_url or DEFAULT_HIBIKI_BASE).rstrip("/")
    url = f"{base}/v1/plan/reservations/gcp/recommendations/cud?viewId=0"
    success, status_code, error, response_data = _call_api(url, org_id, user_id, start_date, end_date, row_number, "target-compute-RCUD", products="compute_engine",
                                                           currency_code=config.currency_code, locale=config.locale)

    if not success:
        return TestExecutionResult(False, status_code, error, False, "Skipped due to API failure")

    _write_single_coverage_rate(response_data, config.workbook_path, config.sheet_name, row_number, config.start_row, 12, "result.products.compute_engine.aggregates.currentCoverageRate", "RCUD")

    script_ok, script_err = _run_quail_script(QUAIL_SCRIPT_PATH, config.workbook_path, config.sheet_name, f"X{row_number}", row_number, "quail-testing.py (RCUD)", response_data)
    return TestExecutionResult(True, status_code, None, script_ok, script_err)


def run_test_scud(config: FrameworkConfig, org_id: str, user_id: str, date_range_str: str, row_number: int) -> TestExecutionResult:
    try:
        start_date, end_date = _parse_dates_from_cell(date_range_str)
    except ValueError as e:
        return TestExecutionResult(False, None, str(e), False, "Skipped")

    base = (config.hibiki_base_url or DEFAULT_HIBIKI_BASE).rstrip("/")
    url = f"{base}/v1/plan/reservations/gcp/recommendations/scud?viewId=0"
    success, status_code, error, response_data = _call_api(url, org_id, user_id, start_date, end_date, row_number, "target-compute-SCUD", products="compute_engine",
                                                           currency_code=config.currency_code, locale=config.locale)

    if not success:
        return TestExecutionResult(False, status_code, error, False, "Skipped due to API failure")

    _write_single_coverage_rate(response_data, config.workbook_path, config.sheet_name, row_number, config.start_row, 13, "result.products.compute_engine.aggregates.currentCoverageRate", "SCUD")

    script_ok, script_err = _run_quail_script(QUAIL_SCRIPT_PATH, config.workbook_path, config.sheet_name, f"AG{row_number}", row_number, "quail-testing.py (SCUD)", response_data)
    return TestExecutionResult(True, status_code, None, script_ok, script_err)
