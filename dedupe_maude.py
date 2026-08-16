#!/usr/bin/env python3
"""
MAUDE Duplicate Problem-Code Cleaner
=====================================

FDA's openFDA MAUDE data repeats the entire product_problems / patient_problems
/ outcome / treatment / type_of_report arrays inside a single event whenever a
report has both an "Initial submission" and a "Followup" (the followup's list
gets concatenated onto the initial one, even when it's identical). That makes
"Device Problem 1" and "Device Problem 2" show the exact same value for a
huge share of records, which inflates any frequency count built by flattening
those columns.

This script removes that duplication in place on a copy of the original
workbook, so all formatting, column widths, fonts, and every other sheet are
preserved exactly — only the duplicated cell values change. It does NOT touch
per-device columns (Manufacturer, Brand Name, Model Number, etc.) — those are
legitimately allowed to repeat across columns when an event involves multiple
physical devices, so deduplicating them would silently delete real data.

Usage
-----
1. Drop one or more MAUDEMetrics .xlsx exports into this folder.
2. Run:  python3 dedupe_maude.py
3. For each input file, a "<name>_deduplicated.xlsx" is written alongside it
   (same styling as the original, values cleaned), plus a
   "<name>_dedup_log.csv" listing exactly what was removed.
"""

import csv
import glob
import os
import re
import sys
from collections import Counter

from openpyxl import load_workbook
from openpyxl.styles import Font

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# Only these are event/report-level arrays that can carry FDA's
# initial+followup duplication. Per-device fields are intentionally excluded.
DEDUPE_BASES = {
    "device problem",
    "patient problem",
    "patient outcome",
    "patient treatment",
    "type of report",
    "source type",
    "remedial action",
    "product_problems",
    "patient_patient_problems",
    "patient_sequence_number_outcome",
    "patient_sequence_number_treatment",
    "type_of_report",
    "source_type",
    "remedial_action",
}

KEY_HEADERS = ("MDR Report Key", "mdr_report_key", "Report Number",
               "report_number", "Event ID", "event_id")

COLUMN_PATTERN = re.compile(r"^(.*?)[\s_]+(\d+)$")


def is_blank(value):
    return value is None or (isinstance(value, str) and value.strip() == "")


def find_column_groups(header_row):
    groups = {}
    for col_idx, cell in enumerate(header_row, start=1):
        header = cell.value
        if header is None:
            continue
        match = COLUMN_PATTERN.match(str(header))
        if not match:
            continue
        base, num = match.group(1), int(match.group(2))
        if base.strip().lower() not in DEDUPE_BASES:
            continue
        groups.setdefault(base, []).append((num, col_idx))
    for base in groups:
        groups[base].sort(key=lambda pair: pair[0])
    return groups


def dedupe_row_values(values):
    seen = set()
    result = []
    for v in values:
        if is_blank(v):
            continue
        text = str(v).strip()
        if text in seen:
            continue
        seen.add(text)
        result.append(v)
    return result


def process_worksheet(ws):
    header_row = ws[1]
    header_to_col = {cell.value: idx for idx, cell in enumerate(header_row, start=1) if cell.value}
    key_col = next((header_to_col[h] for h in KEY_HEADERS if h in header_to_col), None)

    groups = find_column_groups(header_row)
    log_rows = []
    problem_counts = {"Device Problem": Counter(), "Patient Problem": Counter()}

    for base, ordered in groups.items():
        cols = [c for _, c in ordered]
        for row_idx in range(2, ws.max_row + 1):
            original = [ws.cell(row=row_idx, column=c).value for c in cols]
            original_nonblank = [v for v in original if not is_blank(v)]
            deduped = dedupe_row_values(original)

            base_key = base.strip().lower()
            if base_key == "device problem":
                for v in deduped:
                    problem_counts["Device Problem"][str(v).strip()] += 1
            elif base_key == "patient problem":
                for v in deduped:
                    problem_counts["Patient Problem"][str(v).strip()] += 1

            if len(deduped) == len(original_nonblank):
                continue

            record_id = ws.cell(row=row_idx, column=key_col).value if key_col else row_idx
            log_rows.append({
                "Sheet": ws.title,
                "Record": record_id,
                "Field": base,
                "Before": " | ".join(str(v) for v in original_nonblank),
                "After": " | ".join(str(v) for v in deduped),
                "Removed": len(original_nonblank) - len(deduped),
            })

            for i, c in enumerate(cols):
                ws.cell(row=row_idx, column=c).value = deduped[i] if i < len(deduped) else None

    return log_rows, problem_counts


def write_corrected_summary(wb, problem_counts):
    if not any(problem_counts.values()):
        return
    if "Corrected Summary" in wb.sheetnames:
        del wb["Corrected Summary"]
    ws = wb.create_sheet("Corrected Summary")

    row_cursor = 1
    for label, counter in problem_counts.items():
        if not counter:
            continue
        total = sum(counter.values())
        ws.cell(row=row_cursor, column=1, value=label).font = Font(bold=True)
        row_cursor += 1
        ws.cell(row=row_cursor, column=1, value=label)
        ws.cell(row=row_cursor, column=2, value="Frequency (deduplicated)")
        ws.cell(row=row_cursor, column=3, value="Percentage")
        for c in range(1, 4):
            ws.cell(row=row_cursor, column=c).font = Font(bold=True)
        row_cursor += 1
        for value, count in counter.most_common():
            ws.cell(row=row_cursor, column=1, value=value)
            ws.cell(row=row_cursor, column=2, value=count)
            ws.cell(row=row_cursor, column=3, value=f"{100 * count / total:.1f}%")
            row_cursor += 1
        row_cursor += 1

    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 12


def process_file(path):
    name = os.path.splitext(os.path.basename(path))[0]
    print(f"\n=== {os.path.basename(path)} ===")

    wb = load_workbook(path)
    all_logs = []
    combined_counts = {"Device Problem": Counter(), "Patient Problem": Counter()}

    for ws in wb.worksheets:
        log_rows, problem_counts = process_worksheet(ws)
        all_logs.extend(log_rows)
        for label, counter in problem_counts.items():
            combined_counts[label].update(counter)

    if not all_logs:
        print("No duplicate event/report-level fields found. Nothing to do.")
        return

    write_corrected_summary(wb, combined_counts)

    out_path = os.path.join(SCRIPT_DIR, f"{name}_deduplicated.xlsx")
    wb.save(out_path)

    log_path = os.path.join(SCRIPT_DIR, f"{name}_dedup_log.csv")
    with open(log_path, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["Sheet", "Record", "Field", "Before", "After", "Removed"])
        writer.writeheader()
        writer.writerows(all_logs)

    fields_touched = sorted({row["Field"] for row in all_logs})
    records_touched = len({(row["Sheet"], row["Record"]) for row in all_logs})
    total_removed = sum(row["Removed"] for row in all_logs)

    print(f"Records with duplicates removed: {records_touched}")
    print(f"Fields affected: {', '.join(fields_touched)}")
    print(f"Total duplicate values removed: {total_removed}")
    print(f"Cleaned file: {out_path}")
    print(f"Change log:   {log_path}")


def main():
    candidates = sorted(
        f for f in glob.glob(os.path.join(SCRIPT_DIR, "*.xlsx"))
        if not f.endswith("_deduplicated.xlsx") and not os.path.basename(f).startswith("~$")
    )
    if not candidates:
        print(f"No .xlsx files found in {SCRIPT_DIR}. Drop a MAUDEMetrics export here and re-run.")
        sys.exit(1)

    for path in candidates:
        process_file(path)


if __name__ == "__main__":
    main()
