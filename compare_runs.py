"""
Compare two Quail test result workbooks cell-by-cell.

Usage:
    poetry run python compare_runs.py <baseline.xlsx> <new.xlsx> [sheet_name]

Example:
    poetry run python compare_runs.py \
        "Test Results/Otis/2026-07-14/Otis 2026-07-14 v3.xlsx" \
        "Test Results/Otis/2026-07-18/Otis 2026-07-18 v1.xlsx" \
        Otis
"""

import sys
import openpyxl


def compare(baseline_path, new_path, sheet_name=None):
    wb_baseline = openpyxl.load_workbook(baseline_path, data_only=True)
    wb_new = openpyxl.load_workbook(new_path, data_only=True)

    # Auto-detect sheet name if not provided (use first non-default sheet, or first sheet)
    if sheet_name is None:
        sheet_name = wb_baseline.sheetnames[0]

    ws_baseline = wb_baseline[sheet_name]
    ws_new = wb_new[sheet_name]

    header_labels = [
        "totalEstSavings", "savingsRate", "utilRate",
        "currRcud", "currScud", "postRcud", "postScud",
        "covRate", "resTotalCost"
    ]

    sections = [
        ("ALL", 6),
        ("CE", 15),
        ("RCUD", 24),
        ("SCUD", 33),
        ("CloudSQL", 42),
    ]

    print("COMPARISON: %s vs %s (sheet: %s)" % (baseline_path, new_path, sheet_name))
    print("")
    print("| Row | Match | Diff | Max Abs Diff | Max Diff Field (Section) |")
    print("|-----|-------|------|-------------|--------------------------|")

    grand_matches = 0
    grand_diffs = 0

    for row in range(19, 28):
        row_matches = 0
        row_diffs = 0
        max_abs_diff = 0.0
        max_diff_field = ""
        max_diff_section = ""

        for section_name, start_col in sections:
            for i, label in enumerate(header_labels):
                col = start_col + i
                val_baseline = ws_baseline.cell(row=row, column=col).value
                val_new = ws_new.cell(row=row, column=col).value

                if val_baseline is None and val_new is None:
                    continue

                if val_baseline is not None and val_new is not None:
                    try:
                        fb = float(val_baseline)
                        fn = float(val_new)
                        diff = fn - fb
                        if abs(diff) < 0.00001:
                            row_matches += 1
                        else:
                            row_diffs += 1
                            if abs(diff) > max_abs_diff:
                                max_abs_diff = abs(diff)
                                max_diff_field = label
                                max_diff_section = section_name
                    except (ValueError, TypeError):
                        if val_baseline == val_new:
                            row_matches += 1
                        else:
                            row_diffs += 1
                else:
                    row_diffs += 1
                    vb = float(val_baseline) if val_baseline is not None else 0.0
                    vn = float(val_new) if val_new is not None else 0.0
                    diff_val = abs(vn - vb)
                    if diff_val > max_abs_diff:
                        max_abs_diff = diff_val
                        max_diff_field = label
                        max_diff_section = section_name

        total = row_matches + row_diffs
        grand_matches += row_matches
        grand_diffs += row_diffs

        if row_diffs > 0:
            print("| %d | %d/%d | %d/%d | %.5f | %s (%s) |" % (
                row, row_matches, total, row_diffs, total,
                max_abs_diff, max_diff_field, max_diff_section))
        else:
            print("| %d | %d/%d | %d/%d | 0 | — |" % (
                row, row_matches, total, row_diffs, total))

    grand_total = grand_matches + grand_diffs
    print("")
    print("OVERALL: %d cells | %d match | %d differ | %.1f%% match rate" % (
        grand_total, grand_matches, grand_diffs,
        100.0 * grand_matches / grand_total if grand_total > 0 else 0))


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    baseline = sys.argv[1]
    new = sys.argv[2]
    sheet = sys.argv[3] if len(sys.argv) > 3 else None

    compare(baseline, new, sheet)
