"""
Write values from specific JSON keys into Excel cells horizontally (to the right),
with dynamic selection of key prefixes based on JSON structure:

- If result.products.compute_engine exists => use compute_engine paths
- If result.products.cloud_sql (or result.product.cloud_sql) exists => use cloud_sql paths
- If both exist => use result.products.aggregates.<field> (no product-specific node)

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
    # Newer openpyxl (recommended path)
    from openpyxl.utils.cell import (
        coordinate_from_string,
        column_index_from_string,
        get_column_letter,
    )
    HAVE_OPENPYXL_CELL_UTILS = True
except Exception:
    # Fallback: implement minimal helpers if openpyxl utils aren't resolvable
    HAVE_OPENPYXL_CELL_UTILS = False

    def _col_to_index(col_letters: str) -> int:
        """Convert Excel column letters (e.g., 'A', 'Z', 'AA') to 1-based index."""
        col_letters = col_letters.upper()
        n = 0
        for ch in col_letters:
            if not ('A' <= ch <= 'Z'):
                raise ValueError(f"Invalid column letter: {col_letters}")
            n = n * 26 + (ord(ch) - ord('A') + 1)
        return n

    def _index_to_col(index: int) -> str:
        """Convert 1-based column index to Excel letters."""
        if index < 1:
            raise ValueError(f"Invalid column index: {index}")
        letters = []
        while index:
            index, rem = divmod(index - 1, 26)
            letters.append(chr(rem + ord('A')))
        return ''.join(reversed(letters))

    def _coordinate_from_string(address: str) -> Tuple[str, int]:
        """
        Minimal parser: split letters and digits.
        Example: 'B7' -> ('B', 7); 'AA12' -> ('AA', 12)
        """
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

# -------------------- DEFAULTS (per your request) --------------------
JSON_FILE_PATH = ""
EXCEL_FILE_PATH = ""
START_CELL = ""
SHEET_NAME: Optional[str] = ""
# --------------------------------------------------------------------

# The ordered list of fields to extract from the chosen prefix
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


# -------------------- Helpers for JSON traversal --------------------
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


def has_path(data: Dict[str, Any], path_str: str) -> bool:
    """Return True if the dot-path exists in the JSON object."""
    try:
        _ = get_nested_value(data, parse_key_path(path_str))
        return True
    except Exception:
        return False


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


def build_key_paths_based_on_presence(data: Dict[str, Any]) -> List[str]:
    """
    Decide which prefix to use based on presence:
    - If both compute_engine and cloud_sql exist (under result.products or result.product),
      use 'result.products.aggregates.<field>'.
    - Else if compute_engine exists, use 'result.products.compute_engine.aggregates.<field>'
      (fall back to 'result.product.compute_engine...' if needed).
    - Else if cloud_sql exists, use 'result.products.cloud_sql.aggregates.<field>'
      (fall back to 'result.product.cloud_sql...' if needed).
    - Else raise a helpful error.
    """
    # Presence checks
    compute_under_products = has_path(data, "result.products.compute_engine")
    compute_under_product = has_path(data, "result.product.compute_engine")
    cloud_under_products = has_path(data, "result.products.cloud_sql")
    cloud_under_product = has_path(data, "result.product.cloud_sql")

    compute_exists = compute_under_products or compute_under_product
    cloud_exists = cloud_under_products or cloud_under_product

    # If both exist, prefer the generic aggregates path
    if compute_exists and cloud_exists:
        generic_aggregates = "result.aggregates"
        if has_path(data, generic_aggregates):
            return [f"{generic_aggregates}.{field}" for field in FIELDS_IN_ORDER]
        else:
            # If generic path doesn't exist, provide a clear error
            raise KeyError(
                "Both 'compute_engine' and 'cloud_sql' exist, but the generic "
                "'result.products.aggregates' node is missing. "
                "Please add it, or remove one of the product-specific nodes."
            )

    # Only compute_engine exists
    if compute_exists:
        base = "result.products.compute_engine" if compute_under_products else "result.product.compute_engine"
        prefix = f"{base}.aggregates"
        return [f"{prefix}.{field}" for field in FIELDS_IN_ORDER]

    # Only cloud_sql exists
    if cloud_exists:
        base = "result.products.cloud_sql" if cloud_under_products else "result.product.cloud_sql"
        prefix = f"{base}.aggregates"
        return [f"{prefix}.{field}" for field in FIELDS_IN_ORDER]

    # Neither exists
    raise KeyError(
        "Neither 'result.products.compute_engine' nor 'result.products.cloud_sql' "
        "(or their 'result.product.*' variants) exist in the provided JSON."
    )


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
    """
    Given a cell address (e.g., 'B7') and number of steps to the right,
    return the new cell address (e.g., steps=2 -> 'D7').
    Works with either openpyxl utils (if available) or a pure-Python fallback.
    """
    if 'HAVE_OPENPYXL_CELL_UTILS' in globals() and HAVE_OPENPYXL_CELL_UTILS:
        col_letters, row = coordinate_from_string(cell_addr)  # type: ignore[name-defined]
        start_col_idx = column_index_from_string(col_letters)  # type: ignore[name-defined]
        new_col_idx = start_col_idx + steps
        new_col_letters = get_column_letter(new_col_idx)  # type: ignore[name-defined]
        return f"{new_col_letters}{row}"
    else:
        col_letters, row = _coordinate_from_string(cell_addr)
        start_col_idx = _col_to_index(col_letters)
        new_col_idx = start_col_idx + steps
        new_col_letters = _index_to_col(new_col_idx)
        return f"{new_col_letters}{row}"


def write_values_horizontally(
    excel_path: str,
    start_cell: str,
    values: List[Any],
    sheet_name: Optional[str] = None,
) -> None:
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

        for i, value in enumerate(values):
            target_cell = next_cell_right(start_cell, i)
            excel_value = value
            if isinstance(value, (dict, list)):
                excel_value = json.dumps(value, ensure_ascii=False)
            ws[target_cell] = excel_value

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


# -------------------- Main --------------------
def main():
    try:
        validate_paths(JSON_FILE_PATH, EXCEL_FILE_PATH)

        backup_path = backup_excel(EXCEL_FILE_PATH)
        if backup_path:
            print(f"[Info] Backup created: {backup_path}")

        with open(JSON_FILE_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)

        key_paths = build_key_paths_based_on_presence(data)

        extracted_values: List[Any] = []
        for key_str in key_paths:
            val = get_nested_value(data, parse_key_path(key_str))
            extracted_values.append(val)

        write_values_horizontally(
            EXCEL_FILE_PATH,
            START_CELL,
            extracted_values,
            SHEET_NAME,
        )

        headers = [kp.split(".")[-1] for kp in key_paths]
        summary_pairs = ", ".join(f"{h}={v}" for h, v in zip(headers, extracted_values))
        print(
            f"[Success] Wrote {len(extracted_values)} values to "
            f"{EXCEL_FILE_PATH} [{SHEET_NAME or 'Active Sheet'}], starting at {START_CELL} → to the right.\n"
            f"[Details] {summary_pairs}\n"
            f"[Source] Derived from: {key_paths[0].rsplit('.', 1)[0]}"
        )

    except Exception as e:
        print(f"[Error] {e}")


if __name__ == "__main__":
    main()