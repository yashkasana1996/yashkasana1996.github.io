# Test & Reconciliation Report

Generated: 2026-11-30T10:24:51+00:00  
Tool version: 1.1.0

## CSV input -> CSV output

| Rule | Name | Planted errors | Caught | Result |
|---|---|---|---|---|
| R00 | File structure (row has wrong number of columns) | 1 | 1 | PASS |
| R01 | Whitespace clean-up / hidden characters | 5 | 5 | PASS |
| R02 | Standard upper case | 5 | 5 | PASS |
| R03 | Mandatory field blank | 4 | 4 | PASS |
| R04 | Unit of measure standardisation | 5 | 5 | PASS |
| R05 | Date validation / standard format | 7 | 7 | PASS |
| R06 | Duplicate record ID | 4 | 4 | PASS |
| R07 | Possible duplicate (same description + UoM, different ID) | 2 | 2 | PASS |
| R08 | Value not in allowed list | 3 | 3 | PASS |
| R09 | Numeric value / range | 3 | 3 | PASS |
| R10 | Record ID format | 1 | 1 | PASS |
| R11 | Formula-risk characters at start of value | 1 | 1 | PASS |
| R12 | Excel error value (#N/A, #REF! ...) | 1 | 1 | PASS |

| Check | Result | Detail |
|---|---|---|
| Flagged records go to exception file (and only those) | PASS |  |
| Clean/fixed records go to cleaned file | PASS |  |
| No unexpected rule hits (false positives) | PASS |  |
| Reconciliation: input = cleaned + exceptions | PASS | 35 = 9 + 26 |
| Fixed values are correct in cleaned file | PASS |  |
| Every change-log line has record ID, field, rule, timestamp, run ID | PASS |  |
| Every FIX logs old value and new value | PASS |  |
| Source file unchanged (SHA-256) | PASS |  |
| Output files are read-only | PASS |  |
| CSV: formula value neutralised with ' in exception file | PASS |  |

## XLSX input -> XLSX output

| Rule | Name | Planted errors | Caught | Result |
|---|---|---|---|---|
| R00 | File structure (row has wrong number of columns) | 1 | 1 | PASS |
| R01 | Whitespace clean-up / hidden characters | 4 | 4 | PASS |
| R02 | Standard upper case | 5 | 5 | PASS |
| R03 | Mandatory field blank | 4 | 4 | PASS |
| R04 | Unit of measure standardisation | 5 | 5 | PASS |
| R05 | Date validation / standard format | 8 | 8 | PASS |
| R06 | Duplicate record ID | 4 | 4 | PASS |
| R07 | Possible duplicate (same description + UoM, different ID) | 2 | 2 | PASS |
| R08 | Value not in allowed list | 3 | 3 | PASS |
| R09 | Numeric value / range | 4 | 4 | PASS |
| R10 | Record ID format | 1 | 1 | PASS |
| R11 | Formula-risk characters at start of value | 2 | 2 | PASS |
| R12 | Excel error value (#N/A, #REF! ...) | 2 | 2 | PASS |

| Check | Result | Detail |
|---|---|---|
| Flagged records go to exception file (and only those) | PASS |  |
| Clean/fixed records go to cleaned file | PASS |  |
| No unexpected rule hits (false positives) | PASS |  |
| Reconciliation: input = cleaned + exceptions | PASS | 41 = 12 + 29 |
| Fixed values are correct in cleaned file | PASS |  |
| Every change-log line has record ID, field, rule, timestamp, run ID | PASS |  |
| Every FIX logs old value and new value | PASS |  |
| Source file unchanged (SHA-256) | PASS |  |
| Output files are read-only | PASS |  |
| XLSX: formula-looking text stored as TEXT with exact value (not a live formula) | PASS |  |
| XLSX: live formula from source shown as its text, never calculated | PASS |  |
| XLSX: Reviewer_Decision has a drop-down list | PASS |  |
| XLSX: reviewer columns pre-formatted as Text (typed dates stay as typed) | PASS |  |
| XLSX: all cleaned values stored as text (Excel cannot re-format dates/numbers) | PASS |  |
| XLSX: hidden row reported as warning in run summary | PASS |  |
| XLSX: 3 formatted empty rows at end ignored and reported | PASS |  |
| XLSX: sheet name recorded in run summary | PASS |  |

## Control tests (formats, bad input, overwrite guard, review gate)

| Check | Result | Detail |
|---|---|---|
| CSV input -> XLSX output works (control character shown as <0x07>) | PASS |  |
| XLSX input -> CSV output works | PASS |  |
| XLSX with 2 sheets and no --sheet stops (tool will not guess) | PASS |  |
| Unknown sheet name stops | PASS |  |
| .xls (old Excel format) is rejected with instructions | PASS |  |
| No openpyxl installed: XLSX input stops with clear message, nothing written | PASS |  |
| No openpyxl installed: --output-format xlsx stops before writing anything | PASS |  |
| No openpyxl installed: CSV still works | PASS |  |
| Missing column stops run with no output written | PASS |  |
| Non-UTF-8 CSV is rejected (no guessing of encoding) | PASS |  |
| Existing output folder is never overwritten | PASS |  |
| CSV review gate FAILS when reviewer columns are blank | PASS |  |
| CSV review gate PASSES when every exception has decision, name, date | PASS |  |
| CSV review gate FAILS when CORRECTED has no corrected values | PASS |  |
| XLSX review gate FAILS when reviewer columns are blank | PASS |  |
| XLSX review gate PASSES when every exception has decision, name, date | PASS |  |
| XLSX review gate FAILS when CORRECTED has no corrected values | PASS |  |

## Overall: PASS (70 tests)
