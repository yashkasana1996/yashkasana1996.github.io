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
  python erp_cleaner.py clean  <input.csv> [--config config.json] [--out output]
  python erp_cleaner.py check-review <original_exceptions.csv> <reviewed_exceptions.csv>

Only Python 3.8+ standard library is needed. No internet connection is used.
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

TOOL_VERSION = "1.0.0"

RULE_NAMES = {
    "R00": "File structure (row has wrong number of columns)",
    "R01": "Whitespace clean-up",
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
}

REVIEW_DECISIONS = ["APPROVE_PROPOSED", "CORRECTED", "REJECT"]
REVIEW_COLUMNS = ["Reviewer_Decision", "Corrected_Values", "Reviewer_Name", "Review_Date", "Reviewer_Comment"]

ODD_SPACE_CHARS = "   \t\r\n\v\f"
INVISIBLE_CHARS = "​‌‍﻿"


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


def read_source(path, cfg):
    """Read the CSV strictly. Returns (header, rows) where rows = list of (source_row_no, raw_list)."""
    if not os.path.isfile(path):
        raise CleanerError(f"Input file not found: {path}")
    try:
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(f)
            header = next(reader, None)
            if header is None:
                raise CleanerError("Input file is empty.")
            rows = []
            for i, line in enumerate(reader):
                # Source_Row = row number as seen in Excel (header = row 1). Counted per record,
                # so quoted line breaks inside a field cannot shift it.
                rows.append((i + 2, line))
    except UnicodeDecodeError:
        raise CleanerError("Input file is not UTF-8. In Excel use 'Save As > CSV UTF-8 (Comma delimited)'.")
    header = [h.strip() for h in header]
    dupes = sorted({h for h in header if header.count(h) > 1})
    if dupes:
        raise CleanerError(f"Duplicate column names in header: {dupes}")
    missing = [c for c in cfg["expected_columns"] if c not in header]
    if missing:
        raise CleanerError(f"Input is missing required columns: {missing}. Found: {header}")
    return header, rows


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

    def r11_formula_risk(self, rec):
        starts = tuple(self.cfg["R11_formula_risk"]["start_chars"])
        for field, v in rec["_values"].items():
            if v.startswith(starts):
                self._flag(rec, field, "R11",
                           f"Value starts with '{v[0]}' and could run as a formula in Excel/ERP. Verify source.")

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


def write_csv(path, fieldnames, rows):
    with open(path, "x", encoding="utf-8-sig", newline="") as f:  # 'x' = never overwrite
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)
    make_read_only(path)


def clean_command(input_path, config_path, out_base):
    input_path = os.path.abspath(input_path)
    config_path = os.path.abspath(config_path)
    cfg = load_config(config_path)

    started = dt.datetime.now().astimezone()
    stamp = started.strftime("%Y%m%d_%H%M%S")
    src_hash_before = sha256_of(input_path)
    run_id = f"RUN-{stamp}-{src_hash_before[:8]}"

    header, rows = read_source(input_path, cfg)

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
    cleaned_path = os.path.join(out_dir, f"cleaned_{stem}.csv")
    exc_path = os.path.join(out_dir, f"exceptions_{stem}.csv")
    log_path = os.path.join(out_dir, f"change_log_{stem}.csv")
    summary_path = os.path.join(out_dir, "run_summary.txt")

    # 1. cleaned file: Source_Row kept for traceability back to the source
    write_csv(cleaned_path, ["Source_Row"] + header,
              [{"Source_Row": r["_row"], **r["_values"]} for r in clean])

    # 2. exception file: proposed values + issues + blank reviewer columns
    exc_rows = []
    for r in exceptions:
        row = {"Source_Row": r["_row"],
               "Record_ID": r["_values"].get(cfg["record_id_field"], "") or "(blank)",
               "Rules_Triggered": ", ".join(sorted({f["Rule"] for f in r["_flags"]})),
               "Issues": " | ".join(f"[{f['Rule']}] {f['Field']}: {f['Message']}" for f in r["_flags"])}
        for h in header:
            row[h] = excel_safe(r["_values"][h], cfg)
        for c in REVIEW_COLUMNS:
            row[c] = ""
        exc_rows.append(row)
    write_csv(exc_path, ["Source_Row", "Record_ID", "Rules_Triggered", "Issues"] + header + REVIEW_COLUMNS, exc_rows)

    # 3. change log
    log_fields = ["Run_ID", "Timestamp", "Source_Row", "Record_ID", "Field", "Old_Value", "New_Value",
                  "Rule", "Rule_Name", "Action", "Message"]
    write_csv(log_path, log_fields,
              [{k: (excel_safe(v, cfg) if k in ("Old_Value", "New_Value", "Record_ID") else v)
                for k, v in e.items()} for e in cleaner.log])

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
        f"Source unchanged  : {'YES' if source_unchanged else 'NO - INVESTIGATE'} (SHA-256 before = after)",
        "",
        "RECONCILIATION",
        f"  Input records      : {len(rows)}",
        f"  Cleaned records    : {len(clean)}",
        f"  Exception records  : {len(exceptions)}",
        f"  Input = Cleaned + Exceptions : {'PASS' if recon_ok else 'FAIL'}",
        "",
        "RULE ACTIVITY (log lines)",
    ]
    for rule in sorted(RULE_NAMES):
        c = rule_counts.get(rule, {"FIX": 0, "FLAG": 0})
        lines.append(f"  {rule} {RULE_NAMES[rule]:<58} FIX={c['FIX']:<5} FLAG={c['FLAG']}")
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
def check_review_command(original_path, reviewed_path):
    def load(p):
        with open(p, encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))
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
    c = sub.add_parser("clean", help="Clean an input CSV")
    c.add_argument("input")
    c.add_argument("--config", default=os.path.join(here, "config.json"))
    c.add_argument("--out", default=os.path.join(here, "output"))
    r = sub.add_parser("check-review", help="Check a reviewed exception file is complete")
    r.add_argument("original")
    r.add_argument("reviewed")
    a = p.parse_args(argv)
    try:
        if a.cmd == "clean":
            clean_command(a.input, a.config, a.out)
            return 0
        return 0 if check_review_command(a.original, a.reviewed) else 2
    except CleanerError as e:
        print(f"\nSTOPPED: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
