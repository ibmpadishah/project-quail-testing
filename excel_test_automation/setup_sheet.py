"""Create a new workbook for a company by copying the template and populating org details."""

import shutil
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "Quail Testing Template.xlsx"


def create_workbook_for_org(
    org_name: str,
    org_id: str,
    user_id: str,
    global_preference_id: str,
    compute_engine_pref_id: str = "",
    cloud_sql_pref_id: str = "",
    currency_code: str = "USD",
    locale: str = "en-US",
) -> str:
    """Create a new workbook for the org by copying the template file.

    The new workbook is placed in the same directory as the template,
    named '<org_name> <YYYY-MM-DD>.xlsx'. The Template sheet is renamed to the org name.

    Returns the path to the created workbook.
    """
    # Validate that all required fields are non-empty
    missing = []
    if not org_id or not org_id.strip():
        missing.append("org_id")
    if not user_id or not user_id.strip():
        missing.append("user_id")
    if not global_preference_id or not global_preference_id.strip():
        missing.append("global_preference_id")

    if missing:
        raise ValueError(
            f"Cannot set up workbook — the following fields are empty: {', '.join(missing)}. "
            f"Please provide values for all fields."
        )
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"Template not found: {TEMPLATE_PATH}")

    today = date.today().strftime("%Y-%m-%d")
    results_dir = TEMPLATE_PATH.parent / "Test Results" / org_name / today
    results_dir.mkdir(parents=True, exist_ok=True)

    # Determine version number for today's runs
    version = 1
    while True:
        workbook_path = results_dir / f"{org_name} {today} v{version}.xlsx"
        if not workbook_path.exists():
            break
        version += 1

    # Copy the template file (preserves all formatting)
    shutil.copy2(TEMPLATE_PATH, workbook_path)

    # Open and customize
    wb = load_workbook(workbook_path)
    ws = wb["Template"]
    ws.title = org_name

    # Fill in org details
    ws["B1"] = org_id
    ws["B2"] = org_name
    ws["B3"] = user_id
    ws["B5"] = global_preference_id
    ws["B6"] = compute_engine_pref_id
    ws["B7"] = cloud_sql_pref_id
    ws["B8"] = currency_code
    ws["B9"] = locale

    wb.save(workbook_path)
    wb.close()

    return str(workbook_path)
