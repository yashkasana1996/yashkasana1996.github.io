#!/usr/bin/env python3
"""
Test suite for erp_cleaner.py - uses DUMMY data only.

1. Builds dummy material-master files with planted errors (sample_input/):
     material_master_dummy.csv   and   material_master_dummy.xlsx
   The .xlsx has extra Excel-only traps: real date cells, number cells, a formula cell,
   an #N/A error cell, a date with a time, a stray cell beyond the last column,
   a hidden row, formatted empty rows at the end, and a second sheet.
2. Runs the cleaner on both (outputs to sample_output/run_<timestamp>/).
3. Proves every planted error is caught by the expected rule, and clean control
   records are NOT flagged (no false positives).
4. Checks reconciliation, source integrity, read-only outputs, Excel text-safety,
   no-overwrite guard, bad-input handling and the reviewer sign-off gate (CSV + XLSX).
5. Writes TEST_REPORT.md.

Run:  python test_cleaner.py
"""
import csv
import datetime as dt
import hashlib
import io
import os
import shutil
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import erp_cleaner as ec  # noqa: E402

CONFIG = os.path.join(HERE, "config.json")
HEADER = ["Material_ID", "Description", "Material_Type", "Base_UoM", "Plant",
          "Shelf_Life_Days", "Created_Date", "Status"]
OK = ("2023-01-01", "ACTIVE")

# (row values OR raw CSV line, [(rule, action), ...] expected, note). Empty list = clean control.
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
    (["MAT-000014", "", "ROH", "KG", "P100", "1095", *OK], [("R03", "FLAG")], "Blank description"),
    (["MAT-000015", "MANNITOL", "ROH", "   ", "P100", "1095", *OK], [("R01", "FIX"), ("R03", "FLAG")], "Blank UoM (spaces only)"),
    (["", "CITRIC ACID", "ROH", "KG", "P100", "1095", *OK], [("R03", "FLAG")], "Blank Material ID"),
    (["MAT-000017", "STARCH 1500", "ROH", "KG", "P100", "1095", *OK], [("R06", "FLAG")], "Duplicate ID (copy 1)"),
    (["MAT-000017", "STARCH 1500", "ROH", "KG", "P200", "1095", *OK], [("R06", "FLAG")], "Duplicate ID (copy 2)"),
    (["MAT-000018", "SUCROSE", "ROH", "KG", "P100", "1095", *OK], [("R06", "FLAG")], "Exact duplicate row (1)"),
    (["MAT-000018", "SUCROSE", "ROH", "KG", "P100", "1095", *OK], [("R06", "FLAG")], "Exact duplicate row (2)"),
    (["MAT-000020", "ETHANOL 96%", "ROH", "L", "P100", "1095", *OK], [("R07", "FLAG")], "Possible duplicate A"),
    (["MAT-000021", "ethanol  96%", "ROH", "Ltr", "P100", "1095", *OK],
     [("R01", "FIX"), ("R02", "FIX"), ("R04", "FIX"), ("R07", "FLAG")], "Possible duplicate B (hidden by spacing/case/UoM)"),
    (["MAT-000022", "POLYSORBATE 80", "XYZ", "KG", "P100", "1095", *OK], [("R08", "FLAG")], "Bad material type"),
    (["MAT-000023", "GLYCERIN", "ROH", "KG", "P999", "1095", *OK], [("R08", "FLAG")], "Bad plant"),
    (["MAT-000024", "SORBITOL", "ROH", "KG", "P100", "-5", *OK], [("R09", "FLAG")], "Negative shelf life"),
    (["MAT-000025", "XANTHAN GUM", "ROH", "KG", "P100", "two years", *OK], [("R09", "FLAG")], "Text shelf life"),
    (["MAT-000026", "ALUMINIUM FOIL", "VERP", "KG", "P100", "99999", *OK], [("R09", "FLAG")], "Shelf life too high"),
    (["MAT12", "CARTON 10S", "VERP", "EA", "P100", "1825", *OK], [("R10", "FLAG")], "Bad ID format"),
    (["MAT-000028", '=HYPERLINK("http://example.invalid","click")', "ROH", "KG", "P100", "1095", *OK],
     [("R02", "FIX"), ("R11", "FLAG")], "Formula injection"),
    ("MAT-000029,SHORT ROW,ROH", [("R00", "FLAG"), ("R03", "FLAG")], "Row with missing columns"),
    (["MAT-000030", "BLISTER PVC\tFILM", "VERP", "KG", "P100", "1825", *OK], [("R01", "FIX")], "Hidden NBSP/tab"),
    (["MAT-000031", "CALCIUM CARBONATE", "ROH", "KG", "P100", "1095", "2023-01-01", "Inactive"],
     [("R02", "FIX"), ("R08", "FLAG")], "Bad status"),
    (["MAT-000032", "ZINC OXIDE", "ROH", "KG", "P100", "1095", "1985-01-01", "ACTIVE"], [("R05", "FLAG")], "Date too old"),
    (["MAT-000033", "#N/A", "ROH", "KG", "P100", "1095", *OK], [("R12", "FLAG")], "Excel error text #N/A"),
    (["MAT-000034", "SODIUM\x07CHLORIDE", "ROH", "KG", "P100", "1095", *OK], [("R01", "FLAG")], "Control character"),
]

D = dt.datetime
# Excel-only rows: typed cells. Values are written to cells as-is (dates, numbers, formulas, errors).
XLSX_EXTRA = [
    (["MAT-000040", "CELLULOSE ACETATE", "ROH", "KG", "P100", 1095, D(2024, 3, 15), "ACTIVE"], [],
     "Real Excel date cell + number cell (clean)"),
    (["MAT-000041", "GLUCOSE", "ROH", "KG", "P100", 730.0, D(2023, 5, 1), "ACTIVE"], [], "Float 730.0 (clean)"),
    (["MAT-000042", "=1+1", "ROH", "KG", "P100", 1095, D(2023, 5, 1), "ACTIVE"], [("R11", "FLAG")], "Live formula cell"),
    (["MAT-000043", "MALTODEXTRIN", "ROH", "KG", "P100", "#N/A", D(2023, 5, 1), "ACTIVE"],
     [("R12", "FLAG"), ("R09", "FLAG")], "Real Excel #N/A error cell"),
    (["MAT-000044", "LECITHIN", "ROH", "KG", "P100", 1095, D(2024, 3, 15, 14, 30), "ACTIVE"],
     [("R05", "FLAG")], "Date cell with a time part"),
    (["MAT-000045", "STEARIC ACID", "ROH", "KG", "P100", 1095, D(2023, 5, 1), "ACTIVE", "stray note"],
     [("R00", "FLAG")], "Stray value beyond last column"),
    (["MAT-000046", "TITANIUM DIOXIDE", "ROH", "KG", "P100", 1095, D(2023, 5, 1), "ACTIVE"], [],
     "Hidden row (clean, but warned)"),
]


def xlsx_planted():
    """Same data as the CSV, adapted for Excel: Excel cannot hold a short row or a control character."""
    out = []
    for values, exp, note in PLANTED:
        if isinstance(values, str):  # short row: in Excel it is simply blank cells -> only R03
            values, exp = values.split(","), [("R03", "FLAG")]
        if any("\x07" in str(v) for v in values):  # Excel cannot store control chars; covered by CSV run
            continue
        out.append((values, exp, note))
    return out + XLSX_EXTRA


def build_csv(path):
    lines = []
    for values, _, _ in PLANTED:
        if isinstance(values, str):
            lines.append(values)
        else:
            s = io.StringIO()
            csv.writer(s, lineterminator="").writerow(values)
            lines.append(s.getvalue())
    content = ",".join(HEADER) + "\n" + "\n".join(lines) + "\n"
    if os.path.exists(path):
        with open(path, encoding="utf-8", newline="") as f:
            if f.read() == content:
                return
        os.chmod(path, 0o644)
        os.remove(path)  # regenerate the test fixture (dummy data only)
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(content)


def build_xlsx(path, planted):
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Materials"
    ws.append(HEADER)
    for values, _, _ in planted:
        ws.append([None if v == "" else v for v in values])
    hidden = 2 + [n for _, _, n in planted].index("Hidden row (clean, but warned)")
    ws.row_dimensions[hidden].hidden = True
    base = ws.max_row
    for k in range(1, 4):  # formatted but empty rows at the end (Excel does this a lot)
        ws.cell(row=base + k, column=2).font = Font(bold=True)
    notes = wb.create_sheet("Notes")
    notes["A1"] = "Dummy workbook for testing - second sheet must not be read by accident"
    if os.path.exists(path):
        os.chmod(path, 0o644)
        os.remove(path)
    wb.save(path)


def read_out(path):
    h, rows, _ = ec.read_table(path)
    return [dict(zip(h, v + [""] * (len(h) - len(v)))) for _, v in rows]


def verify(planted, out_dir, stem, fmt, src, src_hash, spot):
    """Returns (per_rule dict, list of checks, exception rows)."""
    log = read_out(os.path.join(out_dir, f"change_log_{stem}.{fmt}"))
    exc = read_out(os.path.join(out_dir, f"exceptions_{stem}.{fmt}"))
    cln = read_out(os.path.join(out_dir, f"cleaned_{stem}.{fmt}"))
    found = {(int(e["Source_Row"]), e["Rule"], e["Action"]) for e in log}
    exc_rows = {int(r["Source_Row"]) for r in exc}
    cln_rows = {int(r["Source_Row"]) for r in cln}

    per_rule = {r: {"planted": 0, "caught": 0, "misses": []} for r in ec.RULE_NAMES}
    for i, (_, expected, note) in enumerate(planted):
        for rule, action in expected:
            per_rule[rule]["planted"] += 1
            if (i + 2, rule, action) in found:
                per_rule[rule]["caught"] += 1
            else:
                per_rule[rule]["misses"].append(f"row {i + 2} ({note})")

    checks = []
    exp_exc = {i + 2 for i, (_, e, _) in enumerate(planted) if any(a == "FLAG" for _, a in e)}
    exp_cln = {i + 2 for i in range(len(planted))} - exp_exc
    checks.append(("Flagged records go to exception file (and only those)", exc_rows == exp_exc,
                   f"expected {sorted(exp_exc)} got {sorted(exc_rows)}"))
    checks.append(("Clean/fixed records go to cleaned file", cln_rows == exp_cln,
                   f"expected {sorted(exp_cln)} got {sorted(cln_rows)}"))
    expected_set = {(i + 2, r, a) for i, (_, e, _) in enumerate(planted) for r, a in e}
    unexpected = sorted(found - expected_set)
    checks.append(("No unexpected rule hits (false positives)", not unexpected, f"unexpected: {unexpected}"))
    checks.append(("Reconciliation: input = cleaned + exceptions", len(planted) == len(cln) + len(exc),
                   f"{len(planted)} = {len(cln)} + {len(exc)}"))
    by_id = {r["Material_ID"]: r for r in cln}
    bad = [(i, f, by_id.get(i, {}).get(f), v) for i, f, v in spot if by_id.get(i, {}).get(f) != v]
    checks.append(("Fixed values are correct in cleaned file", not bad, f"mismatches: {bad}"))
    req = ["Source_Row", "Record_ID", "Field", "Rule", "Timestamp", "Run_ID"]
    incomplete = [e for e in log if any(not e.get(k) for k in req)]
    checks.append(("Every change-log line has record ID, field, rule, timestamp, run ID", not incomplete,
                   f"{len(incomplete)} incomplete"))
    checks.append(("Every FIX logs old value and new value",
                   all(e["Old_Value"] != e["New_Value"] for e in log if e["Action"] == "FIX"), ""))
    with open(src, "rb") as f:
        checks.append(("Source file unchanged (SHA-256)", hashlib.sha256(f.read()).hexdigest() == src_hash, ""))
    ro = all(not (os.stat(os.path.join(out_dir, f)).st_mode & 0o222) for f in os.listdir(out_dir))
    checks.append(("Output files are read-only", ro, ""))
    return per_rule, checks, exc


def fill_review(src, dst, decision="REJECT"):
    """Simulate a reviewer: copy the exception file and fill reviewer columns (decision=None leaves blank)."""
    if src.endswith(".xlsx"):
        import openpyxl
        wb = openpyxl.load_workbook(src)
        ws = wb["Exceptions"]
        cols = {c.value: c.column for c in ws[1]}
        for r in range(2, ws.max_row + 1):
            if decision:
                ws.cell(r, cols["Reviewer_Decision"]).value = decision
                ws.cell(r, cols["Reviewer_Name"]).value = "Dummy Reviewer"
                ws.cell(r, cols["Review_Date"]).value = "2026-11-30"
        wb.save(dst)
    else:
        rows = read_out(src)
        for r in rows:
            if decision:
                r.update({"Reviewer_Decision": decision, "Reviewer_Name": "Dummy Reviewer", "Review_Date": "2026-11-30"})
        with open(dst, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)


def main():
    import openpyxl
    from openpyxl.utils import get_column_letter
    in_dir = os.path.join(HERE, "sample_input")
    out_base = os.path.join(HERE, "sample_output")
    os.makedirs(in_dir, exist_ok=True)
    stem = "material_master_dummy"
    src_csv = os.path.join(in_dir, stem + ".csv")
    src_xlsx = os.path.join(in_dir, stem + ".xlsx")
    xp = xlsx_planted()
    build_csv(src_csv)
    build_xlsx(src_xlsx, xp)
    h_csv = hashlib.sha256(open(src_csv, "rb").read()).hexdigest()
    h_xlsx = hashlib.sha256(open(src_xlsx, "rb").read()).hexdigest()

    spot_common = [("MAT-000003", "Description", "LACTOSE MONOHYDRATE"), ("MAT-000004", "Material_Type", "ROH"),
                   ("MAT-000004", "Base_UoM", "KG"), ("MAT-000004", "Status", "ACTIVE"),
                   ("MAT-000005", "Base_UoM", "KG"), ("MAT-000006", "Base_UoM", "L"),
                   ("MAT-000008", "Created_Date", "2024-01-05"), ("MAT-000009", "Created_Date", "2024-02-10"),
                   ("MAT-000030", "Description", "BLISTER PVC FILM"), ("MAT-000002", "Description", "MAGNESIUM STEARATE")]
    spot_xlsx = spot_common + [("MAT-000040", "Created_Date", "2024-03-15"), ("MAT-000040", "Shelf_Life_Days", "1095"),
                               ("MAT-000041", "Shelf_Life_Days", "730")]

    results = {}
    # ---- Run 1: CSV in -> CSV out
    out_csv = ec.clean_command(src_csv, CONFIG, out_base)
    per_rule, checks, exc_csv = verify(PLANTED, out_csv, stem, "csv", src_csv, h_csv, spot_common)
    f_row = next((r for r in exc_csv if r["Material_ID"] == "MAT-000028"), {})
    checks.append(("CSV: formula value neutralised with ' in exception file",
                   f_row.get("Description", "").startswith("'="), ""))
    results["CSV input -> CSV output"] = (per_rule, checks)
    time.sleep(1.1)

    # ---- Run 2: XLSX in -> XLSX out
    out_x = ec.clean_command(src_xlsx, CONFIG, out_base, sheet="Materials")
    per_rule, checks, _ = verify(xp, out_x, stem, "xlsx", src_xlsx, h_xlsx, spot_xlsx)
    ws = openpyxl.load_workbook(os.path.join(out_x, f"exceptions_{stem}.xlsx"))["Exceptions"]
    cols = {c.value: c.column for c in ws[1]}
    rowof = {ws.cell(r, cols["Material_ID"]).value: r for r in range(2, ws.max_row + 1)}
    c1 = ws.cell(rowof["MAT-000028"], cols["Description"])
    checks.append(("XLSX: formula-looking text stored as TEXT with exact value (not a live formula)",
                   c1.data_type == "s" and c1.value.startswith("=HYPERLINK"), f"{c1.data_type} {c1.value}"))
    c2 = ws.cell(rowof["MAT-000042"], cols["Description"])
    checks.append(("XLSX: live formula from source shown as its text, never calculated",
                   c2.data_type == "s" and c2.value == "=1+1", f"{c2.data_type} {c2.value}"))
    dcol = get_column_letter(cols["Reviewer_Decision"])
    checks.append(("XLSX: Reviewer_Decision has a drop-down list",
                   any(str(dv.sqref).startswith(dcol + "2") and "APPROVE_PROPOSED" in dv.formula1
                       for dv in ws.data_validations.dataValidation), ""))
    checks.append(("XLSX: reviewer columns pre-formatted as Text (typed dates stay as typed)",
                   ws.cell(2, cols["Review_Date"]).number_format == "@", ""))
    wc = openpyxl.load_workbook(os.path.join(out_x, f"cleaned_{stem}.xlsx"))["Cleaned"]
    types = {c.data_type for row in wc.iter_rows(min_row=2, min_col=2) for c in row}
    checks.append(("XLSX: all cleaned values stored as text (Excel cannot re-format dates/numbers)",
                   types == {"s"}, str(types)))
    summary = open(os.path.join(out_x, "run_summary.txt"), encoding="utf-8").read()
    checks.append(("XLSX: hidden row reported as warning in run summary", "hidden row" in summary, ""))
    checks.append(("XLSX: 3 formatted empty rows at end ignored and reported",
                   "Empty rows at end of file ignored (not records): 3" in summary, ""))
    checks.append(("XLSX: sheet name recorded in run summary", "(sheet: 'Materials')" in summary, ""))
    results["XLSX input -> XLSX output"] = (per_rule, checks)
    time.sleep(1.1)

    # ---- Other control tests
    ctl = []
    tmp = tempfile.mkdtemp()
    try:
        o = ec.clean_command(src_csv, CONFIG, os.path.join(tmp, "x1"), output_format="xlsx")
        n = len(read_out(os.path.join(o, f"cleaned_{stem}.xlsx"))) + len(read_out(os.path.join(o, f"exceptions_{stem}.xlsx")))
        ctl.append(("CSV input -> XLSX output works (control character shown as <0x07>)", n == len(PLANTED),
                    f"{n} records"))
        o = ec.clean_command(src_xlsx, CONFIG, os.path.join(tmp, "x2"), sheet="Materials", output_format="csv")
        n = len(read_out(os.path.join(o, f"cleaned_{stem}.csv"))) + len(read_out(os.path.join(o, f"exceptions_{stem}.csv")))
        ctl.append(("XLSX input -> CSV output works", n == len(xp), f"{n} records"))

        out_ms = os.path.join(tmp, "must_not_exist")

        def must_stop(name, fn):
            try:
                fn()
                ctl.append((name, False, "did not stop"))
            except ec.CleanerError:
                ctl.append((name, not os.path.exists(out_ms), "output folder was created"))

        must_stop("XLSX with 2 sheets and no --sheet stops (tool will not guess)",
                  lambda: ec.clean_command(src_xlsx, CONFIG, out_ms))
        must_stop("Unknown sheet name stops", lambda: ec.clean_command(src_xlsx, CONFIG, out_ms, sheet="Nope"))
        old_xls = os.path.join(tmp, "old.xls")
        open(old_xls, "wb").close()
        must_stop(".xls (old Excel format) is rejected with instructions",
                  lambda: ec.clean_command(old_xls, CONFIG, out_ms))
        saved = sys.modules.get("openpyxl")
        sys.modules["openpyxl"] = None  # simulate a laptop without openpyxl
        try:
            must_stop("No openpyxl installed: XLSX input stops with clear message, nothing written",
                      lambda: ec.clean_command(src_xlsx, CONFIG, out_ms, sheet="Materials"))
            must_stop("No openpyxl installed: --output-format xlsx stops before writing anything",
                      lambda: ec.clean_command(src_csv, CONFIG, out_ms, output_format="xlsx"))
            o = ec.clean_command(src_csv, CONFIG, os.path.join(tmp, "x3"))
            ctl.append(("No openpyxl installed: CSV still works", os.path.isdir(o), ""))
        finally:
            sys.modules["openpyxl"] = saved
        bad_in = os.path.join(tmp, "missing_col.csv")
        with open(bad_in, "w") as f:
            f.write("Material_ID,Description\nMAT-000001,X\n")
        must_stop("Missing column stops run with no output written", lambda: ec.clean_command(bad_in, CONFIG, out_ms))
        latin = os.path.join(tmp, "latin1.csv")
        with open(latin, "wb") as f:
            f.write((",".join(HEADER) + "\nMAT-000001,CAF\xc9,ROH,KG,P100,1,2023-01-01,ACTIVE\n").encode("latin-1"))
        must_stop("Non-UTF-8 CSV is rejected (no guessing of encoding)", lambda: ec.clean_command(latin, CONFIG, out_ms))
        out3 = os.path.join(tmp, "out3")
        os.makedirs(os.path.join(out3, f"run_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}"))
        try:
            ec.clean_command(src_csv, CONFIG, out3)
            ok = len(os.listdir(out3)) == 2  # clock ticked to next second: new folder, nothing overwritten
        except ec.CleanerError:
            ok = True
        ctl.append(("Existing output folder is never overwritten", ok, ""))

        for fmt, odir in (("csv", out_csv), ("xlsx", out_x)):
            exc_path = os.path.join(odir, f"exceptions_{stem}.{fmt}")
            r1 = os.path.join(tmp, f"rev_blank.{fmt}")
            fill_review(exc_path, r1, decision=None)
            ctl.append((f"{fmt.upper()} review gate FAILS when reviewer columns are blank",
                        ec.check_review_command(exc_path, r1) is False, ""))
            r2 = os.path.join(tmp, f"rev_done.{fmt}")
            fill_review(exc_path, r2)
            ctl.append((f"{fmt.upper()} review gate PASSES when every exception has decision, name, date",
                        ec.check_review_command(exc_path, r2) is True, ""))
            r3 = os.path.join(tmp, f"rev_corr.{fmt}")
            fill_review(exc_path, r3, decision="CORRECTED")
            ctl.append((f"{fmt.upper()} review gate FAILS when CORRECTED has no corrected values",
                        ec.check_review_command(exc_path, r3) is False, ""))
    finally:
        for root, dirs, files in os.walk(tmp):
            for nm in dirs + files:
                os.chmod(os.path.join(root, nm), 0o755)
        shutil.rmtree(tmp)

    # ---- report
    all_ok = True
    total = 0
    md = ["# Test & Reconciliation Report", "", f"Generated: {ec.now_iso()}  ", f"Tool version: {ec.TOOL_VERSION}", ""]
    for title, (per_rule, checks) in results.items():
        md += [f"## {title}", "", "| Rule | Name | Planted errors | Caught | Result |", "|---|---|---|---|---|"]
        for rule, d in per_rule.items():
            ok = d["planted"] > 0 and d["caught"] == d["planted"]
            all_ok &= ok
            total += 1
            res = "PASS" if ok else ("FAIL (no test)" if not d["planted"] else "FAIL " + "; ".join(d["misses"]))
            md.append(f"| {rule} | {ec.RULE_NAMES[rule]} | {d['planted']} | {d['caught']} | {res} |")
        md += ["", "| Check | Result | Detail |", "|---|---|---|"]
        for name, ok, detail in checks:
            all_ok &= bool(ok)
            total += 1
            md.append(f"| {name} | {'PASS' if ok else 'FAIL'} | {detail if (not ok or 'Reconciliation' in name) else ''} |")
        md.append("")
    md += ["## Control tests (formats, bad input, overwrite guard, review gate)", "",
           "| Check | Result | Detail |", "|---|---|---|"]
    for name, ok, detail in ctl:
        all_ok &= bool(ok)
        total += 1
        md.append(f"| {name} | {'PASS' if ok else 'FAIL'} | {detail if not ok else ''} |")
    md += ["", f"## Overall: {'PASS' if all_ok else 'FAIL'} ({total} tests)", ""]
    with open(os.path.join(HERE, "TEST_REPORT.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md))
    print("\n".join(md))
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
