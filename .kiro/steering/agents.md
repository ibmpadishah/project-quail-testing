---
inclusion: always
---

# Quail Test Automation — Agent Instructions

## Running Tests for a Company

When a user asks to run tests for a specific company/org:

1. **Look up org details** from `Org Details.md` in the project root (referenced below).
   The user only needs to provide the **company name**. Look up the Org ID, User ID, and Preference ID from the file.
   If the company is not listed, **or if any of the three fields (Org ID, User ID, Preference ID) are empty/blank**, ask the user for the missing values before proceeding:
   - Org ID (X-Cldy-Org-Id header value)
   - User ID (X-Cldy-User-Id header value)
   - Preference ID

   After obtaining the missing values, update `Org Details.md` so they are available for future runs.

   #[[file:Org Details.md]]

2. **Set up the workbook** from the template:
   ```bash
   poetry run python -m excel_test_automation setup <org_name> <org_id> <user_id> <preference_id>
   ```
   This creates `Test Results/<org_name>/<org_name> <YYYY-MM-DD> v<N>.xlsx` by copying `Quail Testing Template.xlsx`.
   The version number auto-increments (v1, v2, v3…) for multiple runs on the same day.

3. **Run the tests:**
   ```bash
   poetry run python -m excel_test_automation run "Test Results/<org_name>/<org_name> <YYYY-MM-DD> v<N>.xlsx" <org_name>
   ```
   **The test run can take several minutes (3–5+ min for all 9 rows).** Use a generous timeout (e.g., 300000 ms) when executing the command. If the command still times out, find the running process PID and wait for it:
   ```bash
   # Find the PID
   ps aux | grep 'excel_test_automation' | grep -v grep
   # Wait for it to finish (use ignoreWarning: true, timeout: 300000)
   while ps -p <PID> > /dev/null 2>&1; do sleep 5; done; echo "DONE"
   ```
   Do not assume failure just because the command exceeded the default timeout — always check whether the process is still running and wait for it to complete.

4. **If tests fail partway** (e.g., network drops), retry only the failed rows:
   ```bash
   poetry run python -m excel_test_automation run "Test Results/<org_name>/<org_name> <YYYY-MM-DD> v<N>.xlsx" <org_name> --start-row <first_failed_row>
   ```

## Important Notes

- Never hardcode workbook paths, org IDs, or credentials in source files.
- The template file is `Quail Testing Template.xlsx` in the project root. Do not modify it.
- Each company gets its own folder under `Test Results/` with workbook files named with the run date.
- The workbook has atomic saves and file locking to prevent corruption. Do not run multiple test processes against the same workbook simultaneously.
- The test framework writes results back into the Excel workbook (columns F onwards).
- There are 9 test rows by default (rows 17–25), each with different combinations of target coverage, term, and commitment category.
