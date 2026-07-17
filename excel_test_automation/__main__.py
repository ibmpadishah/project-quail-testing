"""Entry point: python -m excel_test_automation"""

import argparse
import logging
import os
import sys

from openpyxl import load_workbook

from excel_test_automation.config import FrameworkConfig
from excel_test_automation.runner import run_all_rows
from excel_test_automation.setup_sheet import create_workbook_for_org

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(name)s: %(message)s", datefmt="%Y-%m-%d %H:%M:%S")
logger = logging.getLogger(__name__)


def _write_environment(workbook_path: str, sheet_name: str, environment: str) -> None:
    """Write the hibiki environment (Local/Production) to cell B4."""
    wb = load_workbook(workbook_path)
    ws = wb[sheet_name]
    ws["B4"] = environment
    wb.save(workbook_path)
    wb.close()


def _cleanup_backups(workbook_path: str) -> None:
    """Delete backup folder and lock file created during the test run."""
    import shutil

    base = os.path.splitext(workbook_path)[0]
    backup_dir = f"{base} Backup"
    lock_file = workbook_path + ".lock"

    removed = 0
    if os.path.isdir(backup_dir):
        shutil.rmtree(backup_dir)
        removed += 1
    if os.path.exists(lock_file):
        os.remove(lock_file)
        removed += 1

    if removed:
        logger.info(f"Cleaned up temporary files")


def cmd_run(args) -> None:
    """Run tests for an existing workbook."""
    workbook_path = args.workbook
    sheet_name = args.sheet

    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    ws = wb[sheet_name]
    org_id = str(ws.cell(row=1, column=2).value).strip()
    user_id = str(ws.cell(row=3, column=2).value).strip()
    global_preference_id = str(ws.cell(row=5, column=2).value).strip()
    compute_engine_pref_id = str(ws.cell(row=6, column=2).value or "").strip()
    cloud_sql_pref_id = str(ws.cell(row=7, column=2).value or "").strip()
    currency_code = str(ws.cell(row=8, column=2).value or "USD").strip() or "USD"
    locale = str(ws.cell(row=9, column=2).value or "en-US").strip() or "en-US"
    wb.close()

    config = FrameworkConfig(
        workbook_path=workbook_path,
        sheet_name=sheet_name,
        start_row=args.start_row,
        api_url="https://commitment-preferences-us.apps.papt.to/v1/preferences",
        global_preference_id=global_preference_id,
        timeout_seconds=30,
        hibiki_base_url=args.hibiki_url,
        compute_engine_pref_id=compute_engine_pref_id or None,
        cloud_sql_pref_id=cloud_sql_pref_id or None,
        currency_code=currency_code,
        locale=locale,
    )

    # Determine and record the hibiki environment
    environment = "Local" if args.hibiki_url and "localhost" in args.hibiki_url else "Production"
    _write_environment(workbook_path, sheet_name, environment)

    logger.info("Starting Quail Test Automation Framework")
    logger.info(f"Workbook: {config.workbook_path}, Sheet: {config.sheet_name}")
    logger.info(f"Environment: {environment}")
    logger.info(f"Global Preference ID: {global_preference_id}, Org: {org_id}, User: {user_id}")
    if compute_engine_pref_id:
        logger.info(f"Compute Engine Pref ID: {compute_engine_pref_id}")
    if cloud_sql_pref_id:
        logger.info(f"Cloud SQL Pref ID: {cloud_sql_pref_id}")
    logger.info(f"Currency: {currency_code}, Locale: {locale}")

    try:
        results = run_all_rows(config, org_id=org_id, user_id=user_id)
    except Exception as e:
        logger.error(f"Error: {e}")
        sys.exit(1)

    total_rows = len(results)
    total_success = sum(1 for row in results for r in row.results if r.success)
    total_requests = sum(len(row.results) for row in results)

    logger.info("=" * 50)
    logger.info(f"Done: {total_rows} rows, {total_success}/{total_requests} preference updates successful")

    # Clean up backup files on successful completion
    if total_success == total_requests:
        _cleanup_backups(workbook_path)


def cmd_setup(args) -> None:
    """Create a new workbook for a company from the template."""
    try:
        workbook_path = create_workbook_for_org(
            org_name=args.org_name,
            org_id=args.org_id,
            user_id=args.user_id,
            global_preference_id=args.global_preference_id,
            compute_engine_pref_id=args.compute_engine_pref_id or "",
            cloud_sql_pref_id=args.cloud_sql_pref_id or "",
            currency_code=args.currency_code or "USD",
            locale=args.locale or "en-US",
        )
        logger.info(f"Created workbook: {workbook_path}")
        logger.info(f"  Org: {args.org_name}, Org ID: {args.org_id}, User ID: {args.user_id}")
    except Exception as e:
        logger.error(f"Setup failed: {e}")
        sys.exit(1)


def main() -> None:
    parser = argparse.ArgumentParser(description="Quail Test Automation Framework")
    subparsers = parser.add_subparsers(dest="command", help="Available commands")

    # --- run command ---
    run_parser = subparsers.add_parser("run", help="Run tests for an existing workbook")
    run_parser.add_argument("workbook", help="Path to the Excel workbook (.xlsx)")
    run_parser.add_argument("sheet", help="Sheet name within the workbook")
    run_parser.add_argument("--start-row", type=int, default=19, help="First data row (default: 19)")
    run_parser.add_argument("--hibiki-url", type=str, default=None, help="Override the hibiki-server base URL (e.g. http://localhost:2020)")

    # --- setup command ---
    setup_parser = subparsers.add_parser("setup", help="Create a new workbook for a company")
    setup_parser.add_argument("org_name", help="Company name (becomes the workbook and sheet name)")
    setup_parser.add_argument("org_id", help="Organization ID (X-Cldy-Org-Id header)")
    setup_parser.add_argument("user_id", help="User ID (X-Cldy-User-Id header)")
    setup_parser.add_argument("global_preference_id", help="Global Preference ID for API calls")
    setup_parser.add_argument("--compute-engine-pref-id", dest="compute_engine_pref_id", default="", help="Preference ID for compute_engine commitment category")
    setup_parser.add_argument("--cloud-sql-pref-id", dest="cloud_sql_pref_id", default="", help="Preference ID for cloud_sql commitment category")
    setup_parser.add_argument("--currency-code", dest="currency_code", default="USD", help="Currency code for API requests (default: USD)")
    setup_parser.add_argument("--locale", dest="locale", default="en-US", help="Locale for API requests (default: en-US)")

    args = parser.parse_args()

    if args.command == "run":
        cmd_run(args)
    elif args.command == "setup":
        cmd_setup(args)
    else:
        parser.print_help()
        sys.exit(1)


if __name__ == "__main__":
    main()
