"""
Write values from specific JSON keys into Excel cells horizontally (to the right),
with dynamic selection and placement rules:

- If only compute_engine exists => use result.products.compute_engine.aggregates.<field>
  (fallback to result.product.compute_engine if needed)
- If only cloud_sql exists => use result.products.cloud_sql.aggregates.<field>
  (fallback to result.product.cloud_sql if needed)
- If both exist =>
    1) Paste result.aggregates.<field> starting at START_CELL
    2) Then continue with result.products.compute_engine.aggregates.<field> (no gap)
    3) Then jump 18 cells to the right and paste result.products.cloud_sql.aggregates.<field>

Requirements:
- openpyxl

Defaults (per your setup):
  JSON:  /Users/shashank/Desktop/VSC/quail-response.json
  Excel: /Users/shashank/Documents/BACKUP Quail - Testing Shashank.xlsx
  Sheet: Otis
  Start: AG17
"""

import json
import os
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook

# ---- Prefer the modern import location; provide fallbacks if not available ----
try:
    from openpyxl.utils.cell import (
        coordinate_from_string,
        column_index_from_string,
        get_column_letter,
    )
    HAVE_OPENPYXL_CELL_UTILS = True
except Exception:
    HAVE_OPENPYXL_CELL_UTILS = False

    def _col_to_index(col_letters: str) -> int:
        col_letters = col_letters.upper()
        n = 0
        for ch in col_letters:
            if not ('A' <= ch <= 'Z'):
                raise ValueError(f"Invalid column letter: {col_letters}")
            n = n * 26 + (ord(ch) - ord('A') + 1)
        return n

    def _index_to_col(index: int) -> str:
        if index < 1:
            raise ValueError(f"Invalid column index: {index}")
        letters = []
        while index:
            index, rem = divmod(index - 1, 26)
            letters.append(chr(rem + ord('A')))
        return ''.join(reversed(letters))

    def coordinate_from_string(address: str) -> Tuple[str, int]:
        if not address or not isinstance(address, str):
            raise ValueError(f"Invalid cell address: {address}")
        i = 0
        while i < len(address) and address[i].isalpha():
            i += 1
        col = address[:i]
        row = address[i:]
        if not col or not row or not row.isdigit():
            raise ValueError(f"Invalid cell address: {address}")
        return col, int(row)

    def column_index_from_string(col_letters: str) -> int:
        return _col_to_index(col_letters)

    def get_column_letter(index: int) -> str:
        return _index_to_col(index)

# -------------------- DEFAULTS (per your request) --------------------
JSON_FILE_PATH = ""
EXCEL_FILE_PATH = ""
START_CELL = ""
SHEET_NAME: Optional[str] = ""
# --------------------------------------------------------------------

# The ordered list of fields to extract from each aggregates node
FIELDS_IN_ORDER = [
    "totalEstimatedSavings",
    "savingsRate",
    "utilizationRate",
    "currentRcudCoverage",
    "currentScudCoverage",
    "postRecRcudCoverage",
    "postRecScudCoverage",
    "coverageRate",
    "reservationTotalCost",
]

# -------------------- JSON helpers --------------------
def validate_paths(json_path: str, excel_path: str) -> None:
    if not os.path.exists(json_path):
        raise FileNotFoundError(f"JSON file not found: {json_path}")
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Excel file not found: {excel_path}")
    if not excel_path.lower().endswith(".xlsx"):
        raise ValueError("Only .xlsx workbooks are supported.")


def parse_key_path(path_str: str) -> List[str]:
    parts = [p for p in path_str.split(".") if p.strip()]
    if not parts:
        raise ValueError(f"Provided key path '{path_str}' is empty or invalid.")
    return parts


def get_nested_value(data: Dict[str, Any], key_path: List[str]) -> Any:
    cursor: Any = data
    traversed = []
    for key in key_path:
        traversed.append(key)
        if not isinstance(cursor, dict):
            raise KeyError(
                f"Path {'/'.join(traversed[:-1])} is not an object; cannot access '{key}'."
            )
        if key not in cursor:
            raise KeyError(
                f"Key '{key}' not found at path: {'.'.join(traversed[:-1])}"
            )
        cursor = cursor[key]
    return cursor


def has_path(data: Dict[str, Any], path_str: str) -> bool:
    try:
        _ = get_nested_value(data, parse_key_path(path_str))
        return True
    except Exception:
        return False


def choose_base(data: Dict[str, Any], primary: str, fallback: str) -> Optional[str]:
    """
    Choose a base path, preferring 'primary' if present, else 'fallback' if present.
    Returns the chosen base or None if neither exists.
    """
    if has_path(data, primary):
        return primary
    if has_path(data, fallback):
        return fallback
    return None


def extract_values_for_prefix(data: Dict[str, Any], prefix: str) -> List[Any]:
    """Extract FIELDS_IN_ORDER from prefix.<field>; raises KeyError if any is missing."""
    values = []
    for field in FIELDS_IN_ORDER:
        full_path = f"{prefix}.{field}"
        values.append(get_nested_value(data, parse_key_path(full_path)))
    return values

# -------------------- Excel helpers --------------------
def backup_excel(excel_path: str) -> Optional[str]:
    try:
        base_dir = os.path.dirname(excel_path)
        base_name = os.path.basename(excel_path)
        name, ext = os.path.splitext(base_name)
        backup_dir = os.path.join(base_dir, f"{name} Backup")
        os.makedirs(backup_dir, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_name = f"{name}.backup_{timestamp}{ext}"
        backup_path = os.path.join(backup_dir, backup_name)
        with open(excel_path, "rb") as src, open(backup_path, "wb") as dst:
            dst.write(src.read())
        return backup_path
    except Exception:
        return None


def next_cell_right(cell_addr: str, steps: int = 1) -> str:
    col_letters, row = coordinate_from_string(cell_addr)
    start_col_idx = column_index_from_string(col_letters)
    new_col_idx = start_col_idx + steps
    new_col_letters = get_column_letter(new_col_idx)
    return f"{new_col_letters}{row}"


def write_values_with_offset(
    excel_path: str,
    base_cell: str,
    values: List[Any],
    offset: int,
    sheet_name: Optional[str] = None,
) -> None:
    """
    Write 'values' horizontally starting at (base_cell shifted right by 'offset' cells).
    Uses file locking and atomic saves to prevent corruption.
    """
    import fcntl
    import tempfile

    lock_path = excel_path + ".lock"
    lock_fd = open(lock_path, "w")

    try:
        fcntl.flock(lock_fd, fcntl.LOCK_EX)

        wb = load_workbook(excel_path)
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                raise ValueError(
                    f"Worksheet '{sheet_name}' not found. Available sheets: {wb.sheetnames}"
                )
            ws = wb[sheet_name]
        else:
            ws = wb.active

        start_cell = next_cell_right(base_cell, offset)
        for i, value in enumerate(values):
            target_cell = next_cell_right(start_cell, i)
            ws[target_cell] = json.dumps(value, ensure_ascii=False) if isinstance(value, (dict, list)) else value

        # Atomic save: write to temp file, then replace
        dir_name = os.path.dirname(excel_path)
        fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir=dir_name)
        os.close(fd)
        try:
            wb.save(tmp_path)
            os.replace(tmp_path, excel_path)
        except Exception:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)
            raise
    finally:
        fcntl.flock(lock_fd, fcntl.LOCK_UN)
        lock_fd.close()

# -------------------- Main logic --------------------
def main():
    try:
        validate_paths(JSON_FILE_PATH, EXCEL_FILE_PATH)

        # backup_path = backup_excel(EXCEL_FILE_PATH)
        # if backup_path:
        #     print(f"[Info] Backup created: {backup_path}")

        with open(JSON_FILE_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)

        # Presence checks
        compute_base_products = "result.products.compute_engine"
        compute_base_product = "result.product.compute_engine"
        cloud_base_products = "result.products.cloud_sql"
        cloud_base_product = "result.product.cloud_sql"

        compute_exists = has_path(data, compute_base_products) or has_path(data, compute_base_product)
        cloud_exists = has_path(data, cloud_base_products) or has_path(data, cloud_base_product)

        # --- Case: both exist -> aggregates, then compute, then gap(18), then cloud ---
        if compute_exists and cloud_exists:
            offsets_used = []

            # 1) result.aggregates.<field>
            generic_prefix = "result.aggregates"
            generic_vals = extract_values_for_prefix(data, generic_prefix)
            write_values_with_offset(EXCEL_FILE_PATH, START_CELL, generic_vals, offset=0, sheet_name=SHEET_NAME)
            offsets_used.append(("result.aggregates", 0))

            # 2) result.products.compute_engine.aggregates.<field> (fallback to result.product.* if needed)
            compute_base = choose_base(data, compute_base_products, compute_base_product)
            if not compute_base:
                raise KeyError("Expected 'compute_engine' node under either 'result.products' or 'result.product'.")
            compute_prefix = f"{compute_base}.aggregates"
            compute_vals = extract_values_for_prefix(data, compute_prefix)
            # Continue immediately after the generic block
            offset_compute = len(FIELDS_IN_ORDER)
            write_values_with_offset(EXCEL_FILE_PATH, START_CELL, compute_vals, offset=offset_compute, sheet_name=SHEET_NAME)
            offsets_used.append((compute_prefix, offset_compute))

            # 3) result.products.cloud_sql.aggregates.<field> (fallback to result.product.* if needed)
            cloud_base = choose_base(data, cloud_base_products, cloud_base_product)
            if not cloud_base:
                raise KeyError("Expected 'cloud_sql' node under either 'result.products' or 'result.product'.")
            cloud_prefix = f"{cloud_base}.aggregates"
            cloud_vals = extract_values_for_prefix(data, cloud_prefix)
            # Jump 18 cells after compute block
            offset_cloud = len(FIELDS_IN_ORDER) * 2 + 18
            write_values_with_offset(EXCEL_FILE_PATH, START_CELL, cloud_vals, offset=offset_cloud, sheet_name=SHEET_NAME)
            offsets_used.append((cloud_prefix, offset_cloud))

            # Summary
            print(
                "[Success] Both products detected. Wrote three blocks:\n"
                f"  • result.aggregates → start {START_CELL}\n"
                f"  • {compute_prefix} → start {next_cell_right(START_CELL, offset_compute)}\n"
                f"  • {cloud_prefix} → start {next_cell_right(START_CELL, offset_cloud)}\n"
                f"Each block includes {len(FIELDS_IN_ORDER)} fields: {', '.join(FIELDS_IN_ORDER)}"
            )
            return

        # --- Case: only compute_engine ---
        if compute_exists:
            base = choose_base(data, compute_base_products, compute_base_product)
            prefix = f"{base}.aggregates"
            vals = extract_values_for_prefix(data, prefix)
            write_values_with_offset(EXCEL_FILE_PATH, START_CELL, vals, offset=0, sheet_name=SHEET_NAME)
            print(
                f"[Success] Only compute_engine present. Wrote {len(vals)} values from '{prefix}' "
                f"starting at {START_CELL}."
            )
            return

        # --- Case: only cloud_sql ---
        if cloud_exists:
            base = choose_base(data, cloud_base_products, cloud_base_product)
            prefix = f"{base}.aggregates"
            vals = extract_values_for_prefix(data, prefix)
            write_values_with_offset(EXCEL_FILE_PATH, START_CELL, vals, offset=0, sheet_name=SHEET_NAME)
            print(
                f"[Success] Only cloud_sql present. Wrote {len(vals)} values from '{prefix}' "
                f"starting at {START_CELL}."
            )
            return

        # --- Neither exists ---
        raise KeyError(
            "Neither 'result.products.compute_engine' nor 'result.products.cloud_sql' "
            "(or their 'result.product.*' variants) exist in the provided JSON."
        )

    except Exception as e:
        print(f"[Error] {e}")

if __name__ == "__main__":
    main()