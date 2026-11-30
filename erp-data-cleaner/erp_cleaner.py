#!/usr/bin/env python3
"""
ERP Data Cleaner - material master pre-migration cleaning tool.

Design principles (GMP / ALCOA+):
  * The source file is only ever READ. Its SHA-256 is checked before and after the run.
  * Every rule is defined in config.json. No hidden logic, no AI, no guessing.
  * Only safe formatting fixes are applied automatically (FIX). Anything doubtful is FLAGGED.
  * A record with ANY flag goes to the exception file (not the cleaned file).
  * Every FIX and FLAG is written to the change log with record ID, field, old value,
    new value, rule, and timestamp.
  * Each run writes to a NEW timestamped folder; existing outputs are never overwritten.
  * Output files are set to read-only after writing.

Usage:
  python erp_cleaner.py clean  <input.csv|input.xlsx> [--sheet NAME] [--output-format same|csv|xlsx]
                               [--config config.json] [--out output]
  python erp_cleaner.py check-review <original_exceptions> <reviewed_exceptions>   (.csv or .xlsx)

CSV needs only the Python 3.8+ standard library. Excel (.xlsx) also needs the 'openpyxl' package.
No internet connection is used.
"""

import argparse
import csv
import datetime as dt
import getpass
import hashlib
import json
import os
import platform
import re
import stat
import sys
from collections import defaultdict

TOOL_VERSION = "1.1.0"

RULE_NAMES = {
    "R00": "File structure (row has wrong number of columns)",
    "R01": "Whitespace clean-up / hidden characters",
    "R02": "Standard upper case",
    "R03": "Mandatory field blank",
    "R04": "Unit of measure standardisation",
    "R05": "Date validation / standard format",
    "R06": "Duplicate record ID",
    "R07": "Possible duplicate (same description + UoM, different ID)",
    "R08": "Value not in allowed list",
    "R09": "Numeric value / range",
    "R10": "Record ID format",
    "R11": "Formula-risk characters at start of value",
    "R12": "Excel error value (#N/A, #REF! ...)",
}

REVIEW_DECISIONS = ["APPROVE_PROPOSED", "CORRECTED", "REJECT"]
REVIEW_COLUMNS = ["Reviewer_Decision", "Corrected_Values", "Reviewer_Name", "Review_Date", "Reviewer_Comment"]

ODD_SPACE_CHARS = "\u00a0\u2007\u202f\t\r\n\v\f"  # become a normal space
INVISIBLE_CHARS = "\u200b\u200c\u200d\ufeff"  # zero-width characters, removed
CONTROL_CHARS_RE = re.compile(r"[\x00-\x08\x0e-\x1f\x7f]")  # flagged, never removed


class CleanerError(Exception):
    """A problem that stops the run before any output is written."""


# --------------------------------------------------------------------------- helpers
def now_iso():
    return dt.datetime.now().astimezone().isoformat(timespec="seconds")


def sha256_of(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def make_read_only(path):
    os.chmod(path, stat.S_IREAD | stat.S_IRGRP | stat.S_IROTH)


def load_config(path):
    try:
        with open(path, encoding="utf-8") as f:
            cfg = json.load(f)
    except FileNotFoundError:
        raise CleanerError(f"Config file not found: {path}")
    except json.JSONDecodeError as e:
        raise CleanerError(f"Config file is not valid JSON ({e}). Fix the config and run again.")
    required = ["config_version", "record_id_field", "expected_columns", "R03_mandatory", "R04_uom",
                "R05_date", "R08_allowed_values", "R09_numeric_range", "R10_id_format", "R11_formula_risk"]
    missing = [k for k in required if k not in cfg]
    if missing:
        raise CleanerError(f"Config is missing sections: {', '.join(missing)}")
    return cfg


SUPPORTED_EXT = {".csv": "csv", ".xlsx": "xlsx"}


def file_format(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in SUPPORTED_EXT:
        return SUPPORTED_EXT[ext]
    if ext in (".xls", ".xlsm", ".xlsb", ".ods"):
        raise CleanerError(f"'{ext}' files are not supported. In Excel use 'Save As > Excel Workbook (*.xlsx)' "
                           "or 'CSV UTF-8 (Comma delimited)'.")
    raise CleanerError(f"Unsupported file type '{ext}'. Use .csv or .xlsx.")


def _openpyxl():
    try:
        import openpyxl  # noqa: F401
        return openpyxl
    except ImportError:
        raise CleanerError("Excel (.xlsx) support needs the 'openpyxl' package, which is not installed. "
                           "Ask IT to install it (it can be installed offline from a wheel file), "
                           "or save the file as 'CSV UTF-8' and run again.")


def excel_cell_to_text(cell, stats):
    """Convert one Excel cell to text WITHOUT guessing. Counts every type conversion for the summary."""
    v = cell.value
    if v is None:
        return ""
    if cell.data_type == "f":  # formula: keep the formula text itself (R11 will flag it)
        stats["formula cells (kept as formula text, flagged by R11)"] += 1
        return v if isinstance(v, str) else str(getattr(v, "text", v))
    if cell.data_type == "e":  # Excel error such as #N/A (R12 will flag it)
        stats["error cells such as #N/A (flagged by R12)"] += 1
        return str(v)
    if isinstance(v, bool):
        stats["TRUE/FALSE cells"] += 1
        return "TRUE" if v else "FALSE"
    if isinstance(v, dt.datetime):
        stats["real Excel date cells (read as YYYY-MM-DD)"] += 1
        if v.time() == dt.time(0, 0):
            return v.date().isoformat()
        return v.isoformat(sep=" ")  # has a time part -> R05 will flag it, nothing is dropped
    if isinstance(v, (dt.date, dt.time)):
        stats["real Excel date cells (read as YYYY-MM-DD)"] += 1
        return v.isoformat()
    if isinstance(v, int):
        stats["number cells"] += 1
        return str(v)
    if isinstance(v, float):
        stats["number cells"] += 1
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v)


def read_table(path, sheet=None):
    """Read a CSV or XLSX as text. Returns (header, rows, info); rows = list of (source_row_no, list_of_text).
    Source_Row is the row number the user sees in Excel (header = row 1)."""
    if not os.path.isfile(path):
        raise CleanerError(f"Input file not found: {path}")
    fmt = file_format(path)
    info = {"format": fmt, "sheet": "", "warnings": [], "type_stats": defaultdict(int)}
    if fmt == "csv":
        if sheet:
            raise CleanerError("--sheet can only be used with .xlsx files.")
        try:
            with open(path, "r", encoding="utf-8-sig", newline="") as f:
                reader = csv.reader(f)
                header = next(reader, None)
                # counted per record, so quoted line breaks inside a field cannot shift the row number
                rows = [(i + 2, line) for i, line in enumerate(reader)]
        except UnicodeDecodeError:
            raise CleanerError("Input file is not UTF-8. In Excel use 'Save As > CSV UTF-8 (Comma delimited)'.")
    else:
        openpyxl = _openpyxl()
        with open(path, "rb") as f:  # opened read-only; formulas are NOT calculated (data_only=False)
            try:
                wb = openpyxl.load_workbook(f, data_only=False)
            except Exception as e:
                raise CleanerError(f"Could not open Excel file ({type(e).__name__}: {e}). "
                                   "Is it password-protected or damaged?")
        if sheet is None:
            if len(wb.sheetnames) > 1:
                raise CleanerError(f"Workbook has {len(wb.sheetnames)} sheets {wb.sheetnames}. "
                                   "Choose one with --sheet \"<name>\" (the tool will not guess).")
            ws = wb[wb.sheetnames[0]]
        elif sheet in wb.sheetnames:
            ws = wb[sheet]
        else:
            raise CleanerError(f"Sheet '{sheet}' not found. Sheets in file: {wb.sheetnames}")
        info["sheet"] = ws.title
        if ws.sheet_state != "visible":
            info["warnings"].append(f"Sheet '{ws.title}' is hidden in the workbook.")
        stats = info["type_stats"]
        all_rows = [[excel_cell_to_text(c, stats) for c in row]
                    for row in ws.iter_rows(min_row=1, max_row=max(ws.max_row, 1))]
        header = all_rows[0] if all_rows else None
        if header is not None:
            while header and header[-1] == "":
                header = header[:-1]
        width = len(header or [])
        rows = []
        for i, vals in enumerate(all_rows[1:]):
            # drop empty cells beyond the header width; anything non-empty there is kept -> R00 flags it
            while len(vals) > width and vals[-1] == "":
                vals = vals[:-1]
            rows.append((i + 2, vals))
        hidden_rows = [r for r, d in ws.row_dimensions.items() if d.hidden and r > 1]
        hidden_cols = [c for c, d in ws.column_dimensions.items() if d.hidden]
        if hidden_rows:
            info["warnings"].append(f"{len(hidden_rows)} hidden row(s) were read and processed: {hidden_rows[:20]}")
        if hidden_cols:
            info["warnings"].append(f"Hidden column(s) were read and processed: {hidden_cols}")
        if ws.merged_cells.ranges:
            info["warnings"].append(f"Merged cells found {[str(m) for m in ws.merged_cells.ranges][:20]}: only the "
                                    "top-left cell holds a value, the others are read as blank.")
    if header is None:
        raise CleanerError("Input file is empty.")
    # completely empty rows at the END are not records (Excel often keeps formatted empty rows)
    trailing = 0
    while rows and all(v == "" for v in rows[-1][1]):
        rows.pop()
        trailing += 1
    info["trailing_empty_rows"] = trailing
    header = [h.strip() for h in header]
    dupes = sorted({h for h in header if header.count(h) > 1})
    if dupes:
        raise CleanerError(f"Duplicate column names in header: {dupes}")
    return header, rows, info


# --------------------------------------------------------------------------- the cleaner
class Cleaner:
    def __init__(self, cfg, run_id):
        self.cfg = cfg
        self.run_id = run_id
        self.log = []  # change log entries
        self.today = dt.date.today()

    # one log line per FIX or FLAG
    def _log(self, rec, field, old, new, rule, action, message):
        entry = {
            "Run_ID": self.run_id,
            "Timestamp": now_iso(),
            "Source_Row": rec["_row"],
            "Record_ID": rec["_values"].get(self.cfg["record_id_field"], "") or "(blank)",
            "Field": field,
            "Old_Value": old,
            "New_Value": new,
            "Rule": rule,
            "Rule_Name": RULE_NAMES[rule],
            "Action": action,
            "Message": message,
        }
        self.log.append(entry)
        rec["_entries"].append(entry)
        if action == "FLAG":
            rec["_flags"].append(entry)

    def _fix(self, rec, field, new, rule, message):
        old = rec["_values"][field]
        if old == new:
            return
        rec["_values"][field] = new
        self._log(rec, field, old, new, rule, "FIX", message)

    def _flag(self, rec, field, rule, message):
        v = rec["_values"].get(field, "")
        self._log(rec, field, v, "", rule, "FLAG", message)

    # ---------------- record-level rules (order matters and is fixed)
    def r00_structure(self, rec, header, raw):
        if len(raw) != len(header):
            self._flag(rec, "(row)", "R00",
                       f"Row has {len(raw)} values but header has {len(header)} columns; "
                       f"data may be shifted. Raw row: {raw!r}")

    def r01_whitespace(self, rec):
        for field, v in list(rec["_values"].items()):
            new = v
            for ch in ODD_SPACE_CHARS:
                new = new.replace(ch, " ")
            for ch in INVISIBLE_CHARS:
                new = new.replace(ch, "")
            new = re.sub(r" {2,}", " ", new).strip()
            self._fix(rec, field, new, "R01", "Removed leading/trailing/double/hidden spaces")
            if CONTROL_CHARS_RE.search(new):
                self._flag(rec, field, "R01",
                           "Contains invisible control character(s) (shown as <0x..> in Excel outputs). "
                           "Not removed automatically: it may hide a missing space or corrupted data.")

    def r11_formula_risk(self, rec):
        starts = tuple(self.cfg["R11_formula_risk"]["start_chars"])
        for field, v in rec["_values"].items():
            if v.startswith(starts):
                self._flag(rec, field, "R11",
                           f"Value starts with '{v[0]}' and could run as a formula in Excel/ERP. Verify source.")

    def r12_excel_error(self, rec):
        errors = {e.upper() for e in self.cfg.get("R12_excel_error", {}).get("values", [])}
        for field, v in rec["_values"].items():
            if v.upper() in errors:
                self._flag(rec, field, "R12",
                           f"'{v}' is an Excel error, not real data. The original value must come from the source.")

    def r02_case(self, rec):
        for field in self.cfg.get("R02_case", {}).get("upper_fields", []):
            if field in rec["_values"]:
                self._fix(rec, field, rec["_values"][field].upper(), "R02", "Converted to standard upper case")

    def r04_uom(self, rec):
        c = self.cfg["R04_uom"]
        field = c["field"]
        v = rec["_values"].get(field, "")
        if v == "":
            return  # blank handled by R03
        key = v.upper()
        if key in c["standard_units"]:
            self._fix(rec, field, key, "R04", "Unit already standard")
        elif key in c["synonyms"]:
            self._fix(rec, field, c["synonyms"][key], "R04", f"Mapped known synonym '{v}' to standard unit")
        else:
            self._flag(rec, field, "R04",
                       f"Unknown unit of measure '{v}'. Allowed: {c['standard_units']}. "
                       "Add to config synonyms only via change control.")

    def r03_mandatory(self, rec):
        for field in self.cfg["R03_mandatory"]["fields"]:
            if rec["_values"].get(field, "") == "":
                self._flag(rec, field, "R03", "Mandatory field is blank")

    def r05_date(self, rec):
        c = self.cfg["R05_date"]
        earliest = dt.datetime.strptime(c["earliest_allowed"], "%Y-%m-%d").date()
        for field in c["fields"]:
            v = rec["_values"].get(field, "")
            if v == "":
                continue  # blank handled by R03
            parsed = None
            for fmt in c["accepted_input_formats"]:
                try:
                    d = dt.datetime.strptime(v, fmt).date()
                except ValueError:
                    continue
                # strict round-trip: rejects things like '5-Jan-2024' or '2024-1-5' that
                # strptime tolerates; we never guess at a partially-matching format
                if d.strftime(fmt).upper() == v.upper():
                    parsed = d
                    break
            if parsed is None:
                if re.fullmatch(r"\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}", v):
                    msg = (f"Date '{v}' uses a numeric day/month format that is ambiguous or invalid "
                           "(e.g. 03/04/2024 could be 3 April or 4 March). Confirm with source document.")
                else:
                    msg = f"'{v}' is not a valid date in accepted formats {c['accepted_input_formats']}"
                self._flag(rec, field, "R05", msg)
                continue
            if c.get("flag_future_dates", True) and parsed > self.today:
                self._flag(rec, field, "R05", f"Date {parsed.isoformat()} is in the future")
                continue
            if parsed < earliest:
                self._flag(rec, field, "R05", f"Date {parsed.isoformat()} is before earliest allowed {earliest}")
                continue
            self._fix(rec, field, parsed.strftime(c["output_format"]), "R05", "Converted date to standard format")

    def r08_allowed(self, rec):
        for field, allowed in self.cfg["R08_allowed_values"].items():
            v = rec["_values"].get(field, "")
            if v != "" and v not in allowed:
                self._flag(rec, field, "R08", f"'{v}' is not an allowed value. Allowed: {allowed}")

    def r09_numeric(self, rec):
        for field, c in self.cfg["R09_numeric_range"].items():
            v = rec["_values"].get(field, "")
            if v == "":
                if c.get("mandatory"):
                    self._flag(rec, field, "R09", "Numeric field is blank")
                continue
            pattern = r"-?\d+" if c.get("integer") else r"-?\d+(\.\d+)?"
            if not re.fullmatch(pattern, v):
                self._flag(rec, field, "R09", f"'{v}' is not a valid {'whole ' if c.get('integer') else ''}number")
                continue
            n = float(v)
            if n < c["min"] or n > c["max"]:
                self._flag(rec, field, "R09", f"{v} is outside allowed range {c['min']}-{c['max']}")

    def r10_id_format(self, rec):
        c = self.cfg["R10_id_format"]
        v = rec["_values"].get(c["field"], "")
        if v != "" and not re.fullmatch(c["regex"], v):
            self._flag(rec, c["field"], "R10", f"'{v}' does not match required ID format {c['regex']}")

    # ---------------- data-set level rules
    def r06_duplicate_id(self, recs):
        field = self.cfg["R06_duplicate_id"]["field"]
        groups = defaultdict(list)
        for r in recs:
            v = r["_values"].get(field, "")
            if v:
                groups[v].append(r)
        for v, group in groups.items():
            if len(group) > 1:
                rows = [g["_row"] for g in group]
                for r in group:
                    self._flag(r, field, "R06",
                               f"ID '{v}' appears {len(group)} times (source rows {rows}). "
                               "Reviewer decides which record survives; none is chosen automatically.")

    def r07_possible_duplicate(self, recs):
        fields = self.cfg["R07_possible_duplicate"]["match_fields"]
        id_field = self.cfg["record_id_field"]
        groups = defaultdict(list)
        for r in recs:
            key = tuple(r["_values"].get(f, "") for f in fields)
            if all(key):
                groups[key].append(r)
        for key, group in groups.items():
            ids = {g["_values"].get(id_field, "") for g in group}
            if len(ids) > 1:
                rows = [g["_row"] for g in group]
                for r in group:
                    self._flag(r, "+".join(fields), "R07",
                               f"Same {fields} = {list(key)} found under different IDs {sorted(ids)} "
                               f"(source rows {rows}). Possible duplicate material.")

    # ---------------- run
    def run(self, header, rows):
        recs = []
        for row_no, raw in rows:
            padded = list(raw) + [""] * (len(header) - len(raw))
            rec = {"_row": row_no, "_values": dict(zip(header, padded[:len(header)])), "_flags": [], "_entries": []}
            rec["_original"] = dict(rec["_values"])
            self.r00_structure(rec, header, raw)
            self.r01_whitespace(rec)
            self.r11_formula_risk(rec)
            self.r12_excel_error(rec)
            self.r02_case(rec)
            self.r04_uom(rec)
            self.r03_mandatory(rec)
            self.r05_date(rec)
            self.r08_allowed(rec)
            self.r09_numeric(rec)
            self.r10_id_format(rec)
            # same Record_ID (final cleaned ID) on every log line of this record
            final_id = rec["_values"].get(self.cfg["record_id_field"], "") or "(blank)"
            for e in rec["_entries"]:
                e["Record_ID"] = final_id
            recs.append(rec)
        self.r06_duplicate_id(recs)
        self.r07_possible_duplicate(recs)
        clean = [r for r in recs if not r["_flags"]]
        exceptions = [r for r in recs if r["_flags"]]
        return recs, clean, exceptions


# --------------------------------------------------------------------------- output
def excel_safe(value, cfg):
    """Display-safety for review files only: stop Excel executing a formula-looking value.
    The cleaned (load) file never contains such values because R11 flags them."""
    s = "" if value is None else str(value)
    if s.startswith(tuple(cfg["R11_formula_risk"]["start_chars"]) + ("-", "\t", "\r")) and not re.fullmatch(r"-\d+(\.\d+)?", s):
        return "'" + s
    return s


XLSX_MAX_CELL = 32767


def _xlsx_text(value):
    """Exact text for an Excel cell. Control characters Excel cannot store are shown as <0x07> etc.
    (only possible in Old_Value of the change log / exception view - R01 removes them from data)."""
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    s = "" if value is None else str(value)
    return ILLEGAL_CHARACTERS_RE.sub(lambda m: f"<0x{ord(m.group(0)):02X}>", s)


def write_table(path, fieldnames, rows, fmt, cfg, safe_cols=(), review_cols=(), sheet_title="Data"):
    """Write CSV or XLSX. Never overwrites. File set read-only afterwards.
    XLSX: every value is stored as TEXT (never as a formula, date or number that Excel could change),
    except Source_Row which is a whole number for sorting."""
    if os.path.exists(path):
        raise CleanerError(f"Refusing to overwrite existing file: {path}")
    if fmt == "csv":
        with open(path, "x", encoding="utf-8-sig", newline="") as f:  # 'x' = never overwrite
            w = csv.DictWriter(f, fieldnames=fieldnames)
            w.writeheader()
            for r in rows:
                w.writerow({k: (excel_safe(v, cfg) if k in safe_cols else v) for k, v in r.items()})
    else:
        openpyxl = _openpyxl()
        from openpyxl.styles import Font, Alignment, PatternFill
        from openpyxl.worksheet.datavalidation import DataValidation
        from openpyxl.utils import get_column_letter
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet_title
        bold = Font(bold=True)
        review_fill = PatternFill("solid", fgColor="FFF2CC")
        widths = {}
        for ci, name in enumerate(fieldnames, 1):
            c = ws.cell(row=1, column=ci)
            c.value = name
            c.data_type = "s"
            c.font = bold
            if name in review_cols:
                c.fill = review_fill
            widths[ci] = len(name)
        for ri, r in enumerate(rows, 2):
            for ci, name in enumerate(fieldnames, 1):
                c = ws.cell(row=ri, column=ci)
                v = r.get(name, "")
                if name == "Source_Row" and isinstance(v, int):
                    c.value = v
                else:
                    text = _xlsx_text(v)
                    if len(text) > XLSX_MAX_CELL:
                        raise CleanerError(f"Value in column {name} (row {ri}) is longer than Excel allows "
                                           f"({XLSX_MAX_CELL} characters). Use --output-format csv.")
                    c.value = text
                    c.data_type = "s"       # force TEXT: '=...' is never saved as a live formula
                    c.number_format = "@"   # Excel 'Text' format: typing here will not auto-convert
                if name in review_cols:
                    c.fill = review_fill
                if name == "Issues":
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                widths[ci] = max(widths[ci], min(len(str(v)), 60))
        for ci, wdt in widths.items():
            ws.column_dimensions[get_column_letter(ci)].width = wdt + 2
        ws.freeze_panes = "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions
        if "Reviewer_Decision" in fieldnames and rows:
            col = get_column_letter(fieldnames.index("Reviewer_Decision") + 1)
            dv = DataValidation(type="list", formula1='"' + ",".join(REVIEW_DECISIONS) + '"', allow_blank=True,
                                showErrorMessage=True, errorTitle="Invalid decision",
                                error="Choose " + ", ".join(REVIEW_DECISIONS))
            dv.add(f"{col}2:{col}{len(rows) + 1}")
            ws.add_data_validation(dv)
        with open(path, "xb") as f:  # 'x' = never overwrite
            wb.save(f)
    make_read_only(path)


def clean_command(input_path, config_path, out_base, sheet=None, output_format="same"):
    input_path = os.path.abspath(input_path)
    config_path = os.path.abspath(config_path)
    cfg = load_config(config_path)

    started = dt.datetime.now().astimezone()
    stamp = started.strftime("%Y%m%d_%H%M%S")
    src_hash_before = sha256_of(input_path)
    run_id = f"RUN-{stamp}-{src_hash_before[:8]}"

    header, rows, info = read_table(input_path, sheet)
    missing = [c for c in cfg["expected_columns"] if c not in header]
    if missing:
        raise CleanerError(f"Input is missing required columns: {missing}. Found: {header}")
    out_fmt = info["format"] if output_format in (None, "same") else output_format
    if out_fmt not in ("csv", "xlsx"):
        raise CleanerError(f"Unknown output format '{output_format}'. Use csv, xlsx or same.")
    if out_fmt == "xlsx":
        _openpyxl()  # fail early, before any output folder is created

    out_dir = os.path.abspath(os.path.join(out_base, f"run_{stamp}"))
    if os.path.commonpath([out_dir, input_path]) == out_dir:
        raise CleanerError("Output folder must not contain the input file.")
    try:
        os.makedirs(out_dir, exist_ok=False)  # fails if it already exists -> never overwrite
    except FileExistsError:
        raise CleanerError(f"Output folder already exists: {out_dir}. Wait a second and run again.")

    cleaner = Cleaner(cfg, run_id)
    recs, clean, exceptions = cleaner.run(header, rows)

    stem = os.path.splitext(os.path.basename(input_path))[0]
    cleaned_path = os.path.join(out_dir, f"cleaned_{stem}.{out_fmt}")
    exc_path = os.path.join(out_dir, f"exceptions_{stem}.{out_fmt}")
    log_path = os.path.join(out_dir, f"change_log_{stem}.{out_fmt}")
    summary_path = os.path.join(out_dir, "run_summary.txt")

    # 1. cleaned file: Source_Row kept for traceability back to the source
    write_table(cleaned_path, ["Source_Row"] + header,
                [{"Source_Row": r["_row"], **r["_values"]} for r in clean], out_fmt, cfg, sheet_title="Cleaned")

    # 2. exception file: proposed values + issues + blank reviewer columns
    exc_rows = []
    for r in exceptions:
        row = {"Source_Row": r["_row"],
               "Record_ID": r["_values"].get(cfg["record_id_field"], "") or "(blank)",
               "Rules_Triggered": ", ".join(sorted({f["Rule"] for f in r["_flags"]})),
               "Issues": " | ".join(f"[{f['Rule']}] {f['Field']}: {f['Message']}" for f in r["_flags"])}
        for h in header:
            row[h] = r["_values"][h]
        for c in REVIEW_COLUMNS:
            row[c] = ""
        exc_rows.append(row)
    write_table(exc_path, ["Source_Row", "Record_ID", "Rules_Triggered", "Issues"] + header + REVIEW_COLUMNS,
                exc_rows, out_fmt, cfg, safe_cols=set(header) | {"Record_ID"}, review_cols=REVIEW_COLUMNS,
                sheet_title="Exceptions")

    # 3. change log
    log_fields = ["Run_ID", "Timestamp", "Source_Row", "Record_ID", "Field", "Old_Value", "New_Value",
                  "Rule", "Rule_Name", "Action", "Message"]
    write_table(log_path, log_fields, cleaner.log, out_fmt, cfg,
                safe_cols={"Old_Value", "New_Value", "Record_ID"}, sheet_title="Change_Log")

    # 4. checks + summary
    src_hash_after = sha256_of(input_path)
    source_unchanged = src_hash_before == src_hash_after
    recon_ok = len(recs) == len(clean) + len(exceptions) == len(rows)
    rule_counts = defaultdict(lambda: {"FIX": 0, "FLAG": 0})
    for e in cleaner.log:
        rule_counts[e["Rule"]][e["Action"]] += 1

    lines = [
        "ERP DATA CLEANER - RUN SUMMARY",
        "=" * 60,
        f"Run ID            : {run_id}",
        f"Run by (login)    : {getpass.getuser()}",
        f"Computer          : {platform.node()}",
        f"Started           : {started.isoformat(timespec='seconds')}",
        f"Finished          : {now_iso()}",
        f"Tool version      : {TOOL_VERSION}",
        f"Config file       : {config_path}",
        f"Config version    : {cfg['config_version']}",
        f"Config SHA-256    : {sha256_of(config_path)}",
        f"Input file        : {input_path}",
        f"Input SHA-256     : {src_hash_before}",
        f"Input format      : {info['format']}" + (f"  (sheet: '{info['sheet']}')" if info["sheet"] else ""),
        f"Output format     : {out_fmt}",
        f"Source unchanged  : {'YES' if source_unchanged else 'NO - INVESTIGATE'} (SHA-256 before = after)",
        "",
        "RECONCILIATION",
        f"  Input records      : {len(rows)}",
        f"  Cleaned records    : {len(clean)}",
        f"  Exception records  : {len(exceptions)}",
        f"  Input = Cleaned + Exceptions : {'PASS' if recon_ok else 'FAIL'}",
        f"  Empty rows at end of file ignored (not records): {info['trailing_empty_rows']}",
        "",
        "RULE ACTIVITY (log lines)",
    ]
    for rule in sorted(RULE_NAMES):
        c = rule_counts.get(rule, {"FIX": 0, "FLAG": 0})
        lines.append(f"  {rule} {RULE_NAMES[rule]:<58} FIX={c['FIX']:<5} FLAG={c['FLAG']}")
    if info["type_stats"]:
        lines += ["", "EXCEL CELL TYPES READ (converted to text, no guessing)"]
        lines += [f"  {k}: {v}" for k, v in sorted(info["type_stats"].items())]
    if info["warnings"]:
        lines += ["", "WARNINGS - reviewer should be aware"] + [f"  ! {w}" for w in info["warnings"]]
    lines += [
        "",
        "OUTPUT FILES (read-only) and SHA-256 fingerprints - recompute to prove no later edits",
        f"  {cleaned_path}\n      SHA-256 {sha256_of(cleaned_path)}",
        f"  {exc_path}\n      SHA-256 {sha256_of(exc_path)}",
        f"  {log_path}\n      SHA-256 {sha256_of(log_path)}",
        "",
        "NEXT STEP: Exceptions must be reviewed and signed off by an authorised reviewer.",
        "Save a COPY of the exception file, fill in the reviewer columns, then run 'check-review'.",
        "Nothing may be loaded to the new ERP until check-review reports PASS.",
    ]
    with open(summary_path, "x", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    make_read_only(summary_path)
    print("\n".join(lines))

    if not source_unchanged or not recon_ok:
        raise CleanerError("Integrity check failed - do NOT use these outputs.")
    return out_dir


# --------------------------------------------------------------------------- review gate
def _read_any_sheet(p):
    """Exception workbooks: read the 'Exceptions' sheet if present, else the only sheet."""
    openpyxl = _openpyxl()
    with open(p, "rb") as f:
        names = openpyxl.load_workbook(f, read_only=True).sheetnames
    return read_table(p, "Exceptions" if "Exceptions" in names else None)


def check_review_command(original_path, reviewed_path):
    def load(p):
        h, rows, _ = read_table(p) if file_format(p) == "csv" else _read_any_sheet(p)
        return [dict(zip(h, vals + [""] * (len(h) - len(vals)))) for _, vals in rows]
    orig, rev = load(original_path), load(reviewed_path)
    problems = []
    if [(r["Source_Row"], r["Record_ID"]) for r in orig] != [(r.get("Source_Row"), r.get("Record_ID")) for r in rev]:
        problems.append("Rows in reviewed file do not match the original exception file "
                        "(rows added, removed, re-ordered, or Source_Row/Record_ID edited).")
    for r in rev:
        row = r.get("Source_Row")
        d = (r.get("Reviewer_Decision") or "").strip().upper()
        if d not in REVIEW_DECISIONS:
            problems.append(f"Source_Row {row}: Reviewer_Decision must be one of {REVIEW_DECISIONS}")
        if d == "CORRECTED" and not (r.get("Corrected_Values") or "").strip():
            problems.append(f"Source_Row {row}: decision CORRECTED but Corrected_Values is empty")
        if not (r.get("Reviewer_Name") or "").strip():
            problems.append(f"Source_Row {row}: Reviewer_Name is blank")
        try:
            dt.datetime.strptime((r.get("Review_Date") or "").strip(), "%Y-%m-%d")
        except ValueError:
            problems.append(f"Source_Row {row}: Review_Date must be YYYY-MM-DD")
    status = "PASS - all exceptions have a documented decision" if not problems else "FAIL - review incomplete"
    report = [f"REVIEW CHECK  {now_iso()}  by {getpass.getuser()}",
              f"Original : {os.path.abspath(original_path)}  SHA-256 {sha256_of(original_path)}",
              f"Reviewed : {os.path.abspath(reviewed_path)}  SHA-256 {sha256_of(reviewed_path)}",
              f"Rows     : {len(rev)}",
              f"RESULT   : {status}"] + [f"  - {p}" for p in problems]
    base = os.path.join(os.path.dirname(os.path.abspath(reviewed_path)),
                        f"review_check_{os.path.splitext(os.path.basename(reviewed_path))[0]}_"
                        f"{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}")
    out, n = base + ".txt", 1
    while os.path.exists(out):  # never overwrite an earlier check report
        n += 1
        out = f"{base}_{n}.txt"
    with open(out, "x", encoding="utf-8") as f:
        f.write("\n".join(report) + "\n")
    print("\n".join(report))
    print(f"\nReport saved: {out}")
    return not problems


# --------------------------------------------------------------------------- CLI
def main(argv=None):
    here = os.path.dirname(os.path.abspath(__file__))
    p = argparse.ArgumentParser(description="ERP data cleaner (rule-based, offline).")
    sub = p.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("clean", help="Clean an input .csv or .xlsx file")
    c.add_argument("input")
    c.add_argument("--sheet", default=None, help="Sheet name (required if the workbook has more than one sheet)")
    c.add_argument("--output-format", choices=["same", "csv", "xlsx"], default="same",
                   help="Format of the output files (default: same as input)")
    c.add_argument("--config", default=os.path.join(here, "config.json"))
    c.add_argument("--out", default=os.path.join(here, "output"))
    r = sub.add_parser("check-review", help="Check a reviewed exception file is complete")
    r.add_argument("original")
    r.add_argument("reviewed")
    a = p.parse_args(argv)
    try:
        if a.cmd == "clean":
            clean_command(a.input, a.config, a.out, sheet=a.sheet, output_format=a.output_format)
            return 0
        return 0 if check_review_command(a.original, a.reviewed) else 2
    except CleanerError as e:
        print(f"\nSTOPPED: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
