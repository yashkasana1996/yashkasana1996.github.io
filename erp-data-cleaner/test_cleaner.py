#!/usr/bin/env python3
"""
Test suite for erp_cleaner.py - uses DUMMY data only.

1. Builds a dummy material-master file with planted errors (sample_input/).
2. Runs the cleaner (outputs to sample_output/run_<timestamp>/).
3. Proves every planted error is caught by the expected rule, and that clean
   control records are NOT flagged (no false positives).
4. Checks reconciliation, source-file integrity, read-only outputs, the
   no-overwrite guard, bad-input handling and the reviewer sign-off gate.
5. Writes TEST_REPORT.md.

Run:  python test_cleaner.py
"""
import csv
import datetime as dt
import hashlib
import os
import shutil
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import erp_cleaner as ec  # noqa: E402

HEADER = ["Material_ID", "Description", "Material_Type", "Base_UoM", "Plant",
          "Shelf_Life_Days", "Created_Date", "Status"]

# Each entry: (row values OR raw CSV line string, [(rule, action), ...] expected, note)
# Expected list empty => clean control record, must land in cleaned file untouched.
PLANTED = [
    (["MAT-000001", "PARACETAMOL 500 MG TABLET", "FERT", "EA", "P100", "730", "2024-01-15", "ACTIVE"], [], "Clean control"),
    (["MAT-000002", "MAGNESIUM STEARATE", "ROH", "KG", "P200", "1095", "2023-06-30", "ACTIVE"], [], "Clean control"),
    (["MAT-000003", "  Lactose   Monohydrate ", "ROH", "KG ", "P100", "1095", "2023-02-01", "ACTIVE"],
     [("R01", "FIX"), ("R02", "FIX")], "Extra spaces + mixed case"),
    (["mat-000004", "Microcrystalline Cellulose", "roh", "kg", "p100", "1825", "2022-11-11", "Active"],
     [("R02", "FIX"), ("R04", "FIX")], "Mixed case in code fields"),
    (["MAT-000005", "POVIDONE K30", "ROH", "Kgs", "P100", "1095", "2023-03-03", "ACTIVE"], [("R04", "FIX")], "UoM synonym Kgs"),
    (["MAT-000006", "PURIFIED WATER", "ROH", "Litre", "P200", "30", "2023-04-04", "ACTIVE"], [("R04", "FIX")], "UoM synonym Litre"),
    (["MAT-000007", "GELATIN CAPSULE SHELL", "VERP", "bucket", "P100", "730", "2023-05-05", "ACTIVE"], [("R04", "FLAG")], "Unknown UoM"),
    (["MAT-000008", "HPMC E5", "ROH", "KG", "P100", "1095", "05-Jan-2024", "ACTIVE"], [("R05", "FIX")], "Date DD-MMM-YYYY"),
    (["MAT-000009", "TALC PURIFIED", "ROH", "KG", "P100", "1095", "20240210", "ACTIVE"], [("R05", "FIX")], "Date YYYYMMDD"),
    (["MAT-000010", "CROSPOVIDONE", "ROH", "KG", "P100", "1095", "31/02/2024", "ACTIVE"], [("R05", "FLAG")], "Invalid date 31 Feb"),
    (["MAT-000011", "SODIUM STARCH GLYCOLATE", "ROH", "KG", "P100", "1095", "03/04/2024", "ACTIVE"], [("R05", "FLAG")], "Ambiguous date"),
    (["MAT-000012", "COLLOIDAL SILICA", "ROH", "KG", "P100", "1095", "not known", "ACTIVE"], [("R05", "FLAG")], "Text in date"),
    (["MAT-000013", "IBUPROFEN 400 MG TABLET", "FERT", "EA", "P100", "730", "2099-12-31", "ACTIVE"], [("R05", "FLAG")], "Future date"),
    (["MAT-000014", "", "ROH", "KG", "P100", "1095", "2023-01-01", "ACTIVE"], [("R03", "FLAG")], "Blank description"),
    (["MAT-000015", "MANNITOL", "ROH", "   ", "P100", "1095", "2023-01-01", "ACTIVE"],
     [("R01", "FIX"), ("R03", "FLAG")], "Blank UoM (spaces only)"),
    (["", "CITRIC ACID", "ROH", "KG", "P100", "1095", "2023-01-01", "ACTIVE"], [("R03", "FLAG")], "Blank Material ID"),
    (["MAT-000017", "STARCH 1500", "ROH", "KG", "P100", "1095", "2023-01-01", "ACTIVE"], [("R06", "FLAG")], "Duplicate ID (copy 1)"),
    (["MAT-000017", "STARCH 1500", "ROH", "KG", "P200", "1095", "2023-01-01", "ACTIVE"], [("R06", "FLAG")], "Duplicate ID (copy 2)"),
    (["MAT-000018", "SUCROSE", "ROH", "KG", "P100", "1095", "2023-01-01", "ACTIVE"], [("R06", "FLAG")], "Exact duplicate row (1)"),
    (["MAT-000018", "SUCROSE", "ROH", "KG", "P100", "1095", "2023-01-01", "ACTIVE"], [("R06", "FLAG")], "Exact duplicate row (2)"),
    (["MAT-000020", "ETHANOL 96%", "ROH", "L", "P100", "1095", "2023-01-01", "ACTIVE"], [("R07", "FLAG")], "Possible duplicate A"),
    (["MAT-000021", "ethanol  96%", "ROH", "Ltr", "P100", "1095", "2023-01-01", "ACTIVE"],
     [("R01", "FIX"), ("R02", "FIX"), ("R04", "FIX"), ("R07", "FLAG")], "Possible duplicate B (hidden by spacing/case/UoM)"),
    (["MAT-000022", "POLYSORBATE 80", "XYZ", "KG", "P100", "1095", "2023-01-01", "ACTIVE"], [("R08", "FLAG")], "Bad material type"),
    (["MAT-000023", "GLYCERIN", "ROH", "KG", "P999", "1095", "2023-01-01", "ACTIVE"], [("R08", "FLAG")], "Bad plant"),
    (["MAT-000024", "SORBITOL", "ROH", "KG", "P100", "-5", "2023-01-01", "ACTIVE"], [("R09", "FLAG")], "Negative shelf life"),
    (["MAT-000025", "XANTHAN GUM", "ROH", "KG", "P100", "two years", "2023-01-01", "ACTIVE"], [("R09", "FLAG")], "Text shelf life"),
    (["MAT-000026", "ALUMINIUM FOIL", "VERP", "KG", "P100", "99999", "2023-01-01", "ACTIVE"], [("R09", "FLAG")], "Shelf life too high"),
    (["MAT12", "CARTON 10S", "VERP", "EA", "P100", "1825", "2023-01-01", "ACTIVE"], [("R10", "FLAG")], "Bad ID format"),
    (["MAT-000028", '=HYPERLINK("http://example.invalid","click")', "ROH", "KG", "P100", "1095", "2023-01-01", "ACTIVE"],
     [("R02", "FIX"), ("R11", "FLAG")], "Formula injection"),
    ('MAT-000029,SHORT ROW,ROH', [("R00", "FLAG"), ("R03", "FLAG")], "Row with missing columns"),
    (["MAT-000030", "BLISTER PVC\tFILM", "VERP", "KG", "P100", "1825", "2023-01-01", "ACTIVE"], [("R01", "FIX")], "Hidden NBSP/tab"),
    (["MAT-000031", "CALCIUM CARBONATE", "ROH", "KG", "P100", "1095", "2023-01-01", "Inactive"], [("R02", "FIX"), ("R08", "FLAG")], "Bad status"),
    (["MAT-000032", "ZINC OXIDE", "ROH", "KG", "P100", "1095", "1985-01-01", "ACTIVE"], [("R05", "FLAG")], "Date too old"),
]


def build_dummy_file(path):
    lines = []
    for values, _, _ in PLANTED:
        if isinstance(values, str):
            lines.append(values)
        else:
            from io import StringIO
            s = StringIO()
            csv.writer(s, lineterminator="").writerow(values)
            lines.append(s.getvalue())
    content = ",".join(HEADER) + "\n" + "\n".join(lines) + "\n"
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            if f.read() != content:
                raise SystemExit(f"{path} exists but differs from the planted data. Delete it to regenerate.")
    else:
        with open(path, "w", encoding="utf-8", newline="") as f:
            f.write(content)


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def main():
    in_dir = os.path.join(HERE, "sample_input")
    out_base = os.path.join(HERE, "sample_output")
    os.makedirs(in_dir, exist_ok=True)
    src = os.path.join(in_dir, "material_master_dummy.csv")
    build_dummy_file(src)
    src_hash = hashlib.sha256(open(src, "rb").read()).hexdigest()

    out_dir = ec.clean_command(src, os.path.join(HERE, "config.json"), out_base)
    print()
    log = read_csv(os.path.join(out_dir, "change_log_material_master_dummy.csv"))
    exc = read_csv(os.path.join(out_dir, "exceptions_material_master_dummy.csv"))
    cln = read_csv(os.path.join(out_dir, "cleaned_material_master_dummy.csv"))

    found = {(int(e["Source_Row"]), e["Rule"], e["Action"]) for e in log}
    exc_rows = {int(r["Source_Row"]) for r in exc}
    cln_rows = {int(r["Source_Row"]) for r in cln}

    # ---- per-rule results
    per_rule = {r: {"planted": 0, "caught": 0, "misses": []} for r in ec.RULE_NAMES}
    for i, (_, expected, note) in enumerate(PLANTED):
        row = i + 2
        for rule, action in expected:
            per_rule[rule]["planted"] += 1
            if (row, rule, action) in found:
                per_rule[rule]["caught"] += 1
            else:
                per_rule[rule]["misses"].append(f"row {row} ({note})")

    checks = []  # (name, passed, detail)

    # routing: rows with any expected FLAG -> exceptions; others -> cleaned
    exp_exc = {i + 2 for i, (_, e, _) in enumerate(PLANTED) if any(a == "FLAG" for _, a in e)}
    exp_cln = {i + 2 for i in range(len(PLANTED))} - exp_exc
    checks.append(("Flagged records go to exception file (and only those)", exc_rows == exp_exc,
                   f"expected {sorted(exp_exc)} got {sorted(exc_rows)}"))
    checks.append(("Clean/fixed records go to cleaned file (no false flags)", cln_rows == exp_cln,
                   f"expected {sorted(exp_cln)} got {sorted(cln_rows)}"))

    # no unexpected rule hits
    expected_set = {(i + 2, r, a) for i, (_, e, _) in enumerate(PLANTED) for r, a in e}
    unexpected = sorted(found - expected_set)
    checks.append(("No unexpected rule hits (false positives)", not unexpected, f"unexpected: {unexpected}"))

    # reconciliation
    n_in = len(PLANTED)
    checks.append(("Reconciliation: input = cleaned + exceptions",
                   n_in == len(cln) + len(exc), f"{n_in} = {len(cln)} + {len(exc)}"))

    # cleaned values spot-checks
    by_row = {r["Material_ID"]: r for r in cln}
    spot = [("MAT-000003", "Description", "LACTOSE MONOHYDRATE"), ("MAT-000004", "Material_Type", "ROH"),
            ("MAT-000004", "Base_UoM", "KG"), ("MAT-000004", "Status", "ACTIVE"), ("MAT-000005", "Base_UoM", "KG"),
            ("MAT-000006", "Base_UoM", "L"), ("MAT-000008", "Created_Date", "2024-01-05"),
            ("MAT-000009", "Created_Date", "2024-02-10"), ("MAT-000030", "Description", "BLISTER PVC FILM"),
            ("MAT-000002", "Description", "MAGNESIUM STEARATE")]
    bad = [(r, f, by_row.get(r, {}).get(f), v) for r, f, v in spot if by_row.get(r, {}).get(f) != v]
    checks.append(("Fixed values are correct in cleaned file", not bad, f"mismatches: {bad}"))

    # change log completeness: every log line has the required audit fields
    req = ["Source_Row", "Record_ID", "Field", "Old_Value", "New_Value", "Rule", "Timestamp", "Run_ID"]
    incomplete = [e for e in log if any(e.get(k) in (None, "") for k in req if k not in ("Old_Value", "New_Value"))]
    checks.append(("Every change-log line has record ID, field, rule, timestamp, run ID", not incomplete,
                   f"{len(incomplete)} incomplete"))
    fixes_ok = all(e["Old_Value"] != e["New_Value"] for e in log if e["Action"] == "FIX")
    checks.append(("Every FIX logs old value and new value", fixes_ok, ""))

    # formula made display-safe in exception file
    f_row = next((r for r in exc if r["Source_Row"] == "30"), {})
    checks.append(("Formula value neutralised in exception file", f_row.get("Description", "").startswith("'="),
                   f_row.get("Description", "")))

    # source integrity + read-only outputs
    checks.append(("Source file unchanged (SHA-256)",
                   hashlib.sha256(open(src, "rb").read()).hexdigest() == src_hash, src_hash[:16]))
    ro = all(not os.access(os.path.join(out_dir, f), os.W_OK) or os.geteuid() == 0 and
             not (os.stat(os.path.join(out_dir, f)).st_mode & 0o222) for f in os.listdir(out_dir))
    checks.append(("Output files are read-only", ro, ""))

    # no-overwrite guard + bad input handling (in temp folder)
    tmp = tempfile.mkdtemp()
    try:
        bad_in = os.path.join(tmp, "missing_col.csv")
        with open(bad_in, "w") as f:
            f.write("Material_ID,Description\nMAT-000001,X\n")
        try:
            ec.clean_command(bad_in, os.path.join(HERE, "config.json"), os.path.join(tmp, "out"))
            ok = False
        except ec.CleanerError:
            ok = not os.path.exists(os.path.join(tmp, "out"))
        checks.append(("Missing column stops run with no output written", ok, ""))

        latin = os.path.join(tmp, "latin1.csv")
        with open(latin, "wb") as f:
            f.write((",".join(HEADER) + "\nMAT-000001,CAF\xc9,ROH,KG,P100,1,2023-01-01,ACTIVE\n").encode("latin-1"))
        try:
            ec.clean_command(latin, os.path.join(HERE, "config.json"), os.path.join(tmp, "out2"))
            ok = False
        except ec.CleanerError:
            ok = True
        checks.append(("Non-UTF-8 file is rejected (no guessing of encoding)", ok, ""))

        # same-second re-run must not overwrite
        out3 = os.path.join(tmp, "out3")
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        os.makedirs(os.path.join(out3, f"run_{stamp}"))
        try:
            ec.clean_command(src, os.path.join(HERE, "config.json"), out3)
            # it may have ticked to next second; then it legitimately created a new folder
            ok = len(os.listdir(out3)) == 2
        except ec.CleanerError:
            ok = True
        checks.append(("Existing output folder is never overwritten", ok, ""))

        # review gate
        exc_path = os.path.join(out_dir, "exceptions_material_master_dummy.csv")
        reviewed = os.path.join(tmp, "reviewed_incomplete.csv")
        shutil.copy(exc_path, reviewed)
        os.chmod(reviewed, 0o644)
        checks.append(("Review gate FAILS when reviewer columns are blank",
                       ec.check_review_command(exc_path, reviewed) is False, ""))
        rows = read_csv(exc_path)
        for r in rows:
            r.update({"Reviewer_Decision": "REJECT", "Reviewer_Name": "Dummy Reviewer", "Review_Date": "2026-11-30"})
        reviewed2 = os.path.join(tmp, "reviewed_complete.csv")
        with open(reviewed2, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)
        checks.append(("Review gate PASSES when every exception has decision, name, date",
                       ec.check_review_command(exc_path, reviewed2) is True, ""))
        rows[0]["Reviewer_Decision"] = "CORRECTED"
        rows[0]["Corrected_Values"] = ""
        with open(reviewed2, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)
        checks.append(("Review gate FAILS when CORRECTED has no corrected values",
                       ec.check_review_command(exc_path, reviewed2) is False, ""))
    finally:
        for root, dirs, files in os.walk(tmp):
            for n in dirs + files:
                os.chmod(os.path.join(root, n), 0o755)
        shutil.rmtree(tmp)

    # ---- report
    all_ok = True
    md = ["# Test & Reconciliation Report", "",
          f"Run folder: `{os.path.relpath(out_dir, HERE)}`  ", f"Generated: {ec.now_iso()}", "",
          "## Rule tests (planted errors)", "",
          "| Rule | Name | Planted errors | Caught | Result |", "|---|---|---|---|---|"]
    for rule, d in per_rule.items():
        ok = d["planted"] > 0 and d["caught"] == d["planted"]
        all_ok &= ok
        md.append(f"| {rule} | {ec.RULE_NAMES[rule]} | {d['planted']} | {d['caught']} | "
                  f"{'PASS' if ok else 'FAIL ' + '; '.join(d['misses']) if d['planted'] else 'FAIL (no test)'} |")
    md += ["", "## Integrity, reconciliation and control tests", "", "| Check | Result | Detail |", "|---|---|---|"]
    for name, ok, detail in checks:
        all_ok &= bool(ok)
        md.append(f"| {name} | {'PASS' if ok else 'FAIL'} | {detail if not ok or 'Reconciliation' in name else ''} |")
    md += ["", f"## Overall: {'PASS' if all_ok else 'FAIL'}", ""]
    with open(os.path.join(HERE, "TEST_REPORT.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md))
    print("\n".join(md))
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
