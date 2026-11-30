# ERP Data Cleaner (material master, offline)

Works with **CSV (.csv)** and **Excel (.xlsx)** files, as input and as output.

This is a simple rule-based tool. It checks and tidies material-master data before you migrate it to a new ERP.
It runs entirely on your laptop. It needs no internet and no AI. Every decision it makes comes from a rule in `config.json`.

## What it does in one picture

```
 your .csv or .xlsx file (never changed)
        │
        ▼
  erp_cleaner.py  ◄── config.json (all rules)
        │
        ├── cleaned_<name>.csv/.xlsx     records with no problems (safe fixes applied)
        ├── exceptions_<name>.csv/.xlsx  records that need a human decision
        ├── change_log_<name>.csv/.xlsx  every fix and every flag, one line each
        └── run_summary.txt        who/when/what, file fingerprints, reconciliation
```

Rule of thumb: **the tool only fixes formatting. Anything that needs judgement is flagged for a person.**

## The rules

| Rule | What it checks | Action | Example |
|---|---|---|---|
| R00 File structure | Row has more or fewer columns than the header | FLAG | `MAT-000029,SHORT ROW,ROH` |
| R01 Whitespace / hidden characters | Spaces at start or end, double spaces, tabs, hidden non-breaking spaces get fixed. Invisible control characters get flagged, because removing them might join two words. | FIX / FLAG | `"  Lactose   Monohydrate "` → `"Lactose Monohydrate"` |
| R02 Case | Material ID, Description, Type, Plant and Status in upper case | FIX | `"roh"` → `"ROH"` |
| R03 Mandatory | Required field is blank | FLAG | Description empty |
| R04 Unit of measure | Known synonym is mapped to the standard unit. Unknown unit is flagged. | FIX / FLAG | `"Kgs"` → `"KG"`; `"bucket"` → flag |
| R05 Date | Accepted formats (`2024-01-05`, `05-Jan-2024`, `20240105`) become `YYYY-MM-DD`. Invalid, ambiguous (`03/04/2024`), future and pre-1990 dates are flagged. | FIX / FLAG | `31/02/2024` → flag |
| R06 Duplicate ID | Same Material ID appears more than once. **All** copies are flagged and the tool never picks one. | FLAG | MAT-000017 twice |
| R07 Possible duplicate | Same description and unit under different IDs (compared after cleaning) | FLAG | `ETHANOL 96%`/L as MAT-000020 and MAT-000021 |
| R08 Allowed values | Type, Plant and Status must be in the fixed lists in the config | FLAG | Plant `P999` |
| R09 Numeric range | Shelf life must be a whole number from 1 to 3650 | FLAG | `-5`, `two years`, `99999` |
| R10 ID format | Material ID must be `MAT-` followed by 6 digits | FLAG | `MAT12` |
| R11 Formula risk | Value starts with `=`, `+` or `@`, or is a live Excel formula | FLAG | `=HYPERLINK(...)`, `=1+1` |
| R12 Excel error | Value is an Excel error such as `#N/A`, `#REF!` or `#VALUE!` | FLAG | Shelf life `#N/A` |

If a record has **any** FLAG, the whole record goes to the exception file. Its safe fixes are still shown there as proposed values.

## How to run it (for non-programmers)

**One-time setup**
1. Ask IT whether Python 3.8 or newer is installed. To check yourself, open the *Command Prompt* (Windows key, type `cmd`, press Enter) and type `python --version`.
2. Copy the whole `erp-data-cleaner` folder to your laptop, for example `C:\erp-data-cleaner`.
3. **For Excel files only:** the extra package `openpyxl` is needed. The laptop has no internet, so IT can download two files on another PC (`openpyxl` and `et_xmlfile` wheel files from pypi.org), check them per your IT policy, copy them over, and run
   `python -m pip install --no-index --find-links C:\wheels openpyxl`.
   Check with `python -c "import openpyxl"`: no message means it worked. CSV files work without it.

**Every run**
1. Have your data as **Excel Workbook (.xlsx)** or **CSV UTF-8**. Old `.xls` files must be re-saved as `.xlsx`. Row 1 must hold the column names, exactly:
   `Material_ID, Description, Material_Type, Base_UoM, Plant, Shelf_Life_Days, Created_Date, Status`
2. Open the Command Prompt and type one of these:
   ```
   cd C:\erp-data-cleaner
   python erp_cleaner.py clean "C:\path\to\your_file.csv"
   python erp_cleaner.py clean "C:\path\to\your_file.xlsx"
   python erp_cleaner.py clean "C:\path\to\your_file.xlsx" --sheet "Materials"
   ```
   - If the workbook has **more than one sheet**, you must name the sheet with `--sheet`. The tool will not guess.
   - Outputs come out in the **same format as the input**. To choose, add `--output-format xlsx` or `--output-format csv`.
3. The screen shows a summary. Look for `Input = Cleaned + Exceptions : PASS` and `Source unchanged : YES`. For Excel input, also read the **WARNINGS** section (hidden rows or columns, merged cells, hidden sheet).
4. Your results are in a new folder, `output\run_<date>_<time>\`. These files are read-only on purpose.

**Reviewing exceptions (required before any ERP load)**
1. Open `exceptions_<name>.csv` or `.xlsx`. Excel will say it is read-only, which is expected. **Save As** a new name, for example `exceptions_<name>_REVIEWED.xlsx`. In the Excel version the yellow columns are for you, and `Reviewer_Decision` has a drop-down list.
2. For every row, read the `Issues` column and fill in:
   - `Reviewer_Decision`: one of `APPROVE_PROPOSED`, `CORRECTED`, or `REJECT`
   - `Corrected_Values`: required if you chose CORRECTED, for example `Base_UoM=KG; Created_Date=2024-04-03`
   - `Reviewer_Name`, `Review_Date` (type it as `2026-11-30`), and optionally `Reviewer_Comment`
3. Check the review is complete:
   ```
   python erp_cleaner.py check-review "output\run_...\exceptions_<name>.csv" "C:\path\exceptions_<name>_REVIEWED.csv"
   ```
   It must say **PASS**. A `review_check_*.txt` report is saved next to your reviewed file. Keep it with the migration records.

**Running the self-test**
`python test_cleaner.py` runs all tests on the dummy data and rewrites `TEST_REPORT.md`.

## How Excel files are handled (no guessing)

| In your Excel file | What the tool does |
|---|---|
| Real date cell | Read as `YYYY-MM-DD`. If it has a time part, it is flagged (R05). |
| Number cell | Read as text: `1095` stays `1095`, and `730.0` becomes `730` |
| Formula cell (`=...`) | **Not calculated.** The formula text is kept and flagged (R11). The real value must come from the source system. |
| Error cell (`#N/A` ...) | Flagged (R12) |
| Value to the right of the last column | Flagged (R00) |
| Hidden rows or columns, merged cells, hidden sheet | Processed, and listed as WARNINGS in `run_summary.txt` |
| Formatted but empty rows at the bottom | Ignored, and the count is reported in the summary (they are not records) |
| Several sheets | You must choose one with `--sheet` |

In Excel **outputs**, every value is stored as **text**. Excel can't then turn `2024-01-05` into a different date format, drop leading zeros, or run a formula-looking value. It may show small green "number stored as text" triangles, which you can ignore. Invisible control characters can't be stored in Excel, so they are shown as `<0x07>` and so on. That only happens in flagged records and the change log, never in the cleaned file.

## Changing rules

All rules are in `config.json`. Examples are adding a UoM synonym or a new plant code. Change them only through your change-control process, and increase `config_version` each time. Every run records the config version and its SHA-256 fingerprint, so you can always prove which rules were used.

## How this supports ALCOA+

| Principle | How |
|---|---|
| Attributable | Login name, computer, Run ID on every log line |
| Legible | Plain CSV and text, with a plain-English message per issue |
| Contemporaneous | Timestamp with time zone on every log line |
| Original | Source is only read. SHA-256 is checked before and after. |
| Accurate | Fixes are limited to formatting. Everything else is flagged. Covered by 70 automated tests (CSV and Excel). |
| Complete | Reconciliation: input = cleaned + exceptions. Every fix and flag is logged. |
| Consistent | Fixed rule order, one config, same input gives the same result |
| Enduring / Available | New folder per run, nothing overwritten, read-only files, SHA-256 fingerprints |

## Known limits and risks (read before real use)

1. **Not a validated system yet.** Before GMP use, it needs your CSV (computerised system validation) process: a risk assessment, IQ/OQ on the target laptop with these tests as a starting point, and QA approval of `config.json`.
2. **Login name is not an electronic signature.** The reviewer's name typed in the CSV does not meet 21 CFR Part 11 / Annex 11 signature rules. Use your approved sign-off method, such as a signed printout or your QMS, alongside the check-review report.
3. **Excel can silently change CSV data when you save.** For example, it can turn `2024-01-05` into `05/01/2024` or strip leading zeros. Never re-save a cleaned CSV in Excel. Use the file exactly as produced. Prefer `.xlsx` output if people will open it in Excel. Compare the SHA-256 in `run_summary.txt` if in doubt.
4. **Leading zeros already lost in Excel can't be recovered.** If a source cell held `00123` as a number, Excel stored `123`. The tool reads what is in the file. Check the ID format rule (R10) results.
5. **The reviewed exception file is not re-cleaned automatically.** Corrected records must go back through the tool, or through your controlled load process.
6. **Formula check covers `=`, `+` and `@` only.** A leading `-` is allowed because negative numbers are legitimate. The shelf-life rule still catches bad negatives.
7. **Possible-duplicate matching is exact** (after cleaning). Near-matches like "ETHANOL 96 %" vs "ETHANOL 96%" are not caught. That would need fuzzy matching, which is deliberately left out to keep every decision explainable.
8. **Material master only.** Vendor, customer or batch data need their own column list and rules in a separate config.
9. Dates like `5-Jan-2024` (no leading zero) are flagged, not converted. This is strict on purpose.

**Use dummy or masked data only for testing.** The `output/` folder is excluded from git so real results are never committed by mistake.
