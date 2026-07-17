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

   **Environment flag (`--hibiki-url`):**
   - If the user says **"local"** or **"localhost"** → use `--hibiki-url http://localhost:2020`
   - If the user says **"prod"** or **"production"** → do NOT pass `--hibiki-url` (the default production URL is used automatically)
   - Do NOT use `--base-url` — that flag does not exist. Always use `--hibiki-url`.

   ```bash
   # Localhost example:
   poetry run python -m excel_test_automation run "Test Results/<org_name>/<YYYY-MM-DD>/<org_name> <YYYY-MM-DD> v<N>.xlsx" <org_name> --hibiki-url http://localhost:2020

   # Production example (no --hibiki-url needed):
   poetry run python -m excel_test_automation run "Test Results/<org_name>/<YYYY-MM-DD>/<org_name> <YYYY-MM-DD> v<N>.xlsx" <org_name>
   ```

   **The test run takes varying amounts of time (3–10+ min for all 9 rows).** Do NOT use a fixed timeout. Instead, run the command in the background and poll every 30 seconds to check if the process is still running:
   ```bash
   # Start the test run in the background
   poetry run python -m excel_test_automation run "<workbook_path>" <org_name> [options] &
   TEST_PID=$!
   echo "Started test run with PID: $TEST_PID"
   ```
   Then poll every 30 seconds until the process completes.
   **CRITICAL: You MUST set `timeout: 600000` (10 minutes) on the poll command.** The default 120s timeout is far too short — tests routinely take 5–10 minutes. If you don't set a long timeout, the poll will exit early and you'll mistakenly think the process failed.
   **IMPORTANT: Do NOT use `wait $TEST_PID`** — each tool call runs in a separate shell, so `wait` cannot track a PID from a previous shell invocation. It will return exit code 1 misleadingly. Use only `ps -p` polling:
   ```bash
   # Poll every 30s — ALWAYS use timeout: 600000 on this command
   # Do NOT use `wait` — it fails across shell sessions
   while ps -p $TEST_PID > /dev/null 2>&1; do sleep 30; done; echo "DONE"
   ```
   If the poll command itself times out (exit code -1 or similar), the process is likely still running. Find the PID and poll again:
   ```bash
   # Find the PID if lost — scope to the specific workbook filename
   ps aux | grep 'excel_test_automation' | grep '<workbook_filename>' | grep -v grep
   # Resume polling — ALWAYS use timeout: 600000
   while ps -p <PID> > /dev/null 2>&1; do sleep 30; done; echo "DONE"
   ```
   Do not assume failure just because the command exceeded the timeout — always check whether the process is still running and wait for it to complete. Never start a second run against the same workbook.

4. **Before retrying or starting a new run — MANDATORY pre-flight check:**

   If a run exits with a non-zero code, times out, or you need to retry for any reason, you MUST complete ALL of these steps before executing another run command:
   ```bash
   # Step 1: Check if a process is already running for THIS SPECIFIC workbook
   ps aux | grep 'excel_test_automation' | grep '<workbook_filename>' | grep -v grep

   # Step 2: If a process is found for THIS workbook, kill it and wait for confirmation
   kill <PID>; sleep 2; ps aux | grep '<workbook_filename>' | grep -v grep

   # Step 3: Remove stale lock files for this workbook
   rm -f "<workbook_path>.lock"

   # Step 4: Only NOW may you start a new run
   ```
   **Do NOT skip any step. Do NOT start a new run if Step 1 shows a running process for the same workbook — kill it first.**
   **Do NOT kill processes for OTHER workbooks** — another session may be running tests for a different org simultaneously. Only match against the specific workbook filename (e.g., `Mayo 2026-07-16 v1.xlsx`).
   Running the command in foreground mode (without `&`) also counts as starting a process. Never use `| tail`, `| head`, or pipe the run command — this spawns a subshell that creates a second process.

5. **If tests fail partway** (e.g., network drops), retry only the failed rows:
   ```bash
   poetry run python -m excel_test_automation run "Test Results/<org_name>/<YYYY-MM-DD>/<org_name> <YYYY-MM-DD> v<N>.xlsx" <org_name> --start-row <first_failed_row>
   ```

## Comparing Test Results

When a user asks to compare two test runs, use the existing `compare_runs.py` script in the project root. Do NOT recreate or inline the comparison logic.

```bash
poetry run python compare_runs.py "<baseline_workbook_path>" "<new_workbook_path>" <sheet_name>
```

The sheet name is typically the org name (e.g., `Otis`, `BellCA`, `Mayo`). It's optional — defaults to the first sheet if omitted.

The script outputs a row-wise summary table showing matches, differences, max absolute difference, and which field/section has the largest diff.

## Important Notes

- Never hardcode workbook paths, org IDs, or credentials in source files.
- The template file is `Quail Testing Template.xlsx` in the project root. Do not modify it.
- Each company gets its own folder under `Test Results/` with workbook files named with the run date.
- The workbook has atomic saves and file locking to prevent corruption. Do not run multiple test processes against the same workbook simultaneously.
- The test framework writes results back into the Excel workbook (columns F onwards).
- There are 9 test rows by default (rows 19–27), each with different combinations of target coverage, term, and commitment category.
