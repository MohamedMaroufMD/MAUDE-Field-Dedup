# maude-field-dedup

A standalone script that removes duplicate values from **inside individual FDA MAUDE / openFDA device-event records** — for example, a report where `Device Problem 1` and `Device Problem 2` are the exact same code, or `Patient Problem 1`–`4` is really just two problems listed twice.

This tool works at the **field level, within a single row**. It does not detect or merge duplicate reports/rows (e.g. two separate rows that are actually the same MDR event reported twice) — that's a different problem and is handled by a separate tool.

## Why this is needed

FDA's openFDA `device/event` API can return the same problem code more than once inside a single event's array fields. This most often happens when a report has both an `"Initial submission"` and a `"Followup"` — the followup's problem list gets appended to the initial one even when it's identical, so the event ends up with a doubled array.

Example — raw API response for one real MDR report:

```
GET https://api.fda.gov/device/event.json?search=mdr_report_key:22837135
```

```json
"type_of_report": ["Initial submission", "Followup"],
"product_problems": [
  "Incorrect, Inadequate or Imprecise Result or Readings",
  "Incorrect, Inadequate or Imprecise Result or Readings"
]
```

When that record is exported to Excel (e.g. via a MAUDE export tool that flattens array fields into numbered columns), it shows up as:

| Device Problem 1 | Device Problem 2 |
|---|---|
| Incorrect, Inadequate or Imprecise Result or Readings | Incorrect, Inadequate or Imprecise Result or Readings |

Any frequency count or chart built by tallying all `Device Problem N` columns will count that problem **twice for one event**, silently inflating the true rate. Across a real 631-record export, this pattern affected 88% of records and inflated total problem-code counts by roughly 90–95%.

## What it fixes

The script scans an Excel export and, **within each row only**, removes exact duplicate values from these array-style fields:

| Field (column header) | Also matches (raw/underscore-style headers) |
|---|---|
| Device Problem | `product_problems` |
| Patient Problem | `patient_patient_problems` |
| Patient Outcome | `patient_sequence_number_outcome` |
| Patient Treatment | `patient_sequence_number_treatment` |
| Type Of Report | `type_of_report` |
| Source Type | `source_type` |
| Remedial Action | `remedial_action` |

It works whether your columns are named `Device Problem 1`, `Device Problem 2`, … (human-readable export style) or `product_problems_1`, `product_problems_2`, … (raw field-name export style).

## What it deliberately does NOT touch

Per-device columns — `Manufacturer`, `Brand Name`, `Model Number`, `Catalog Number`, `Lot Number`, `Product Code`, `Device Availability`, `Device Operator`, `Manufacturer Country`, etc. — are left completely alone. When an event involves multiple physical devices, it's normal and correct for `Manufacturer 1` and `Manufacturer 2` to be identical (two devices from the same maker). Deduplicating those would silently delete real data, so the script only ever touches the event/report-level array fields listed above.

It also does not merge, drop, or flag duplicate **rows**. If the same MDR report appears twice in your export as two separate rows, this tool will not catch that.

## Requirements

- Python 3.8+
- [openpyxl](https://pypi.org/project/openpyxl/)

## Installation

```bash
git clone https://github.com/MohamedMaroufMD/maude-field-dedup.git
cd maude-field-dedup
pip install -r requirements.txt
```

## Usage

1. Drop one or more `.xlsx` exports into the same folder as `dedupe_maude.py`.
2. Run:

   ```bash
   python3 dedupe_maude.py
   ```

3. For each input file found, the script creates two new files alongside it:

   - **`<name>_deduplicated.xlsx`** — a full copy of your original workbook (same formatting, column widths, fonts, all other sheets untouched) with the duplicate values in the fields above cleared out, plus a new **`Corrected Summary`** sheet containing recalculated Device Problem and Patient Problem frequency tables based on the deduplicated data.
   - **`<name>_dedup_log.csv`** — a full audit trail of every change made: sheet, record identifier, field, the before/after value list, and how many duplicates were removed. Nothing is changed silently.

Your original file is never modified — it's opened read-only and a corrected copy is written next to it.

The script will process every `.xlsx` file it finds in its folder in one run (it skips its own `_deduplicated.xlsx` outputs and Excel lock files like `~$file.xlsx`).

## Example output

```
=== MyExport.xlsx ===
Records with duplicates removed: 599
Fields affected: Device Problem, Patient Outcome, Patient Problem, Type Of Report
Total duplicate values removed: 1690
Cleaned file: MyExport_deduplicated.xlsx
Change log:   MyExport_dedup_log.csv
```

## How a record is identified in the log

The script looks for one of these columns (in order) to label each affected row in the log: `MDR Report Key`, `mdr_report_key`, `Report Number`, `report_number`, `Event ID`, `event_id`. If none of those exist, it falls back to the row number.

## Notes

- This tool does not connect to the internet or to any FDA API — it only reads and rewrites the Excel file(s) you give it locally.
- Data from openFDA/MAUDE is unvalidated per FDA's own disclaimer; this script only removes exact duplicate entries already present in your export, it does not otherwise alter, judge, or correct the underlying report content.

## License

MIT — see [LICENSE](LICENSE).
