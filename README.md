# Quail Testing Framework

Automated test framework that reads parameters from an Excel workbook, updates commitment preferences via API, executes test recommendations, and writes results back.

## Setup

```bash
poetry install
```

## Usage

### 1. Create a new org sheet from the template

```bash
poetry run python -m excel_test_automation setup <workbook> <org_name> <org_id> <user_id> <global_preference_id>
```

Example:
```bash
poetry run python -m excel_test_automation setup ~/Desktop/KiroTest.xlsx Otis 129629 633675 7b9d3849-daa3-47b2-9050-83889e1529d9
```

This creates a new sheet named after the org, pre-filled with the 9 standard test rows from the template.

### 2. Run tests for an org

```bash
poetry run python -m excel_test_automation run <workbook> <sheet_name>
```

Example:
```bash
poetry run python -m excel_test_automation run ~/Desktop/KiroTest.xlsx Otis
```

Optionally start from a specific row (useful for retrying failures):
```bash
poetry run python -m excel_test_automation run ~/Desktop/KiroTest.xlsx Otis --start-row 21
```

## Template (template.xlsx)

The template contains 9 test scenarios with varying combinations of:
- Usage profile (date ranges)
- Target coverage strategy (60%–90%)
- Term preference (1 year, 3 year, Mix N%)
- Commitment category (RCUDs, FCUDs, Mix N%)

## Excel Layout (per org sheet)

| Cell | Content |
|------|---------|
| B1 | Org ID (X-Cldy-Org-Id header) |
| B2 | Org Name |
| B3 | User ID (X-Cldy-User-Id header) |
| B5 | Global Preference ID |
| B17+ | Date range (e.g., "20th May - 31st May") |
| C17+ | Target coverage (percentage) |
| D17+ | Term preference ("1 year", "3 year", "Mix N%") |
| E17+ | Commitment category ("RCUDs", "FCUDs", "Mix N%") |

## Pipeline per Row

1. Update usage-profile, target-coverage, term, commitment-category preferences
2. Call target-all API → write results to columns F-W and AP-AX, coverage rates to rows 8/9/12
3. Call target-compute-RCUD → write results from column X, coverage rate to row 10
4. Call target-compute-SCUD → write results from column AG, coverage rate to row 11

## Safety Features

- **Atomic saves** — writes go to a temp file first, then atomically replace the original
- **File locking** — prevents corruption from concurrent writes
- **Backups** — created before each script write operation

## Project Structure

```
quail-testing/
├── excel_test_automation/   # Main package
│   ├── __main__.py          # CLI entry point (setup + run commands)
│   ├── config.py            # Configuration dataclass
│   ├── runner.py            # Orchestrates the test pipeline
│   ├── test_executor.py     # API calls and Excel writes
│   ├── value_mapper.py      # Cell values → API payloads
│   ├── setup_sheet.py       # Template → new org sheet
│   └── safe_write.py        # Atomic file writes with locking
├── scripts/                 # Quail response parsers
├── requests/                # API curl templates (docs only)
├── response/                # API response JSON storage
├── template.xlsx            # Base template for new orgs
├── pyproject.toml
└── README.md
```
