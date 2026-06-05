---
inclusion: always
---

# Quail Test Automation — Agent Instructions

## Running Tests for a Company

When a user asks to run tests for a specific company/org:

1. **Look up org details** from `Org Details.md` in the project root (referenced below).
   The user only needs to provide the **company name**. Look up the Org ID, User ID, Global Preference ID, Compute Engine Pref ID, Cloud SQL Pref ID, Currency Code, and Locale from the file.
   If the company is not listed, **or if any of the required fields (Org ID, User ID, Global Preference ID) are empty/blank**, ask the user for the missing values before proceeding:
   - Org ID (X-Cldy-Org-Id header value)
   - User ID (X-Cldy-User-Id header value)
   - Global Preference ID
   - Compute Engine Pref ID (commitment-category preference ID for compute_engine service)
   - Cloud SQL Pref ID (commitment-category preference ID for cloud_sql service)
   - Currency Code (default: USD; BellCA uses CAD)
   - Locale (default: en-US; BellCA uses en-CA)

   After obtaining the missing values, update `Org Details.md` so they are available for future runs.

   #[[file:Org Details.md]]

   **Before proceeding**, confirm with the user the currency and locale that will be used for the test run. For example:
   > "I'll run tests for BellCA using **CAD** / **en-CA**. Does that look correct?"

   Wait for the user to confirm before setting up the workbook or running tests.

2. **Set up the workbook** from the template:
   ```bash
   poetry run python -m excel_test_automation setup <org_name> <org_id> <user_id> <global_preference_id> --compute-engine-pref-id <ce_pref_id> --cloud-sql-pref-id <cs_pref_id> --currency-code <currency_code> --locale <locale>
   ```
   For BellCA, use `--currency-code CAD --locale en-CA`. For all other orgs, the defaults (`USD` / `en-US`) apply and can be omitted.
   This creates `Test Results/<org_name>/<YYYY-MM-DD>/<org_name> <YYYY-MM-DD> v<N>.xlsx` by copying `Quail Testing Template.xlsx`.
   The version number auto-increments (v1, v2, v3…) for multiple runs on the same day.

3. **Run the tests:**
   ```bash
   poetry run python -m excel_test_automation run "Test Results/<org_name>/<YYYY-MM-DD>/<org_name> <YYYY-MM-DD> v<N>.xlsx" <org_name>
   ```
   **The test run takes varying amounts of time (3–10+ min for all 9 rows).** Do NOT use a fixed timeout. Instead, run the command in the background and poll every 30 seconds to check if the process is still running:
   ```bash
   # Start the test run in the background
   poetry run python -m excel_test_automation run "<workbook_path>" <org_name> [options] &
   TEST_PID=$!
   echo "Started test run with PID: $TEST_PID"
   ```
   Then poll every 30 seconds until the process completes:
   ```bash
   # Poll every 30s (use ignoreWarning: true, timeout: 300000)
   while ps -p $TEST_PID > /dev/null 2>&1; do sleep 30; done; wait $TEST_PID; echo "EXIT CODE: $?"
   ```
   If the poll command itself times out, find the PID and poll again:
   ```bash
   # Find the PID if lost
   ps aux | grep 'excel_test_automation' | grep -v grep
   # Resume polling (use ignoreWarning: true, timeout: 300000)
   while ps -p <PID> > /dev/null 2>&1; do sleep 30; done; echo "DONE"
   ```
   Do not assume failure just because the command exceeded the default timeout — always check whether the process is still running and wait for it to complete.

4. **If tests fail partway** (e.g., network drops), retry only the failed rows:
   ```bash
   poetry run python -m excel_test_automation run "Test Results/<org_name>/<YYYY-MM-DD>/<org_name> <YYYY-MM-DD> v<N>.xlsx" <org_name> --start-row <first_failed_row>
   ```

## Important Notes

- Never hardcode workbook paths, org IDs, or credentials in source files.
- The template file is `Quail Testing Template.xlsx` in the project root. Do not modify it.
- Each company gets its own folder under `Test Results/` with workbook files named with the run date.
- The workbook has atomic saves and file locking to prevent corruption. Do not run multiple test processes against the same workbook simultaneously.
- The test framework writes results back into the Excel workbook (columns F onwards).
- There are 9 test rows by default (rows 19–27), each with different combinations of target coverage, term, and commitment category.
