# Test & Reconciliation Report

Run folder: `sample_output/run_20261130_101802`  
Generated: 2026-11-30T10:18:02+00:00

## Rule tests (planted errors)

| Rule | Name | Planted errors | Caught | Result |
|---|---|---|---|---|
| R00 | File structure (row has wrong number of columns) | 1 | 1 | PASS |
| R01 | Whitespace clean-up | 4 | 4 | PASS |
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

## Integrity, reconciliation and control tests

| Check | Result | Detail |
|---|---|---|
| Flagged records go to exception file (and only those) | PASS |  |
| Clean/fixed records go to cleaned file (no false flags) | PASS |  |
| No unexpected rule hits (false positives) | PASS |  |
| Reconciliation: input = cleaned + exceptions | PASS | 33 = 9 + 24 |
| Fixed values are correct in cleaned file | PASS |  |
| Every change-log line has record ID, field, rule, timestamp, run ID | PASS |  |
| Every FIX logs old value and new value | PASS |  |
| Formula value neutralised in exception file | PASS |  |
| Source file unchanged (SHA-256) | PASS |  |
| Output files are read-only | PASS |  |
| Missing column stops run with no output written | PASS |  |
| Non-UTF-8 file is rejected (no guessing of encoding) | PASS |  |
| Existing output folder is never overwritten | PASS |  |
| Review gate FAILS when reviewer columns are blank | PASS |  |
| Review gate PASSES when every exception has decision, name, date | PASS |  |
| Review gate FAILS when CORRECTED has no corrected values | PASS |  |

## Overall: PASS
