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
    preference_id: str,
) -> str:
    """Create a new workbook for the org by copying the template file.

    The new workbook is placed in the same directory as the template,
    named '<org_name> <YYYY-MM-DD>.xlsx'. The Template sheet is renamed to the org name.

    Returns the path to the created workbook.
    """
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"Template not found: {TEMPLATE_PATH}")

    today = date.today().strftime("%Y-%m-%d")
    results_dir = TEMPLATE_PATH.parent / "Test Results" / org_name
    results_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = results_dir / f"{org_name} {today}.xlsx"

    if workbook_path.exists():
        raise ValueError(f"Workbook already exists: {workbook_path}")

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
    ws["B5"] = preference_id

    wb.save(workbook_path)
    wb.close()

    return str(workbook_path)
