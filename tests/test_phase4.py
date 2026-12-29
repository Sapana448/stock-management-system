"""Phase 4 checks: loader + validator + Errors sheet + backup.

Run from the project root (venv active), AFTER building both workbooks:
    python -m src.sample_data --force
    python -m src.sample_data --errors --force
    python tests/test_phase4.py
Your real workbook is never modified: every test works on a temporary copy.
"""
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd
from openpyxl import load_workbook

from src import backup, config, excel_writer, loader, validator
from src.sample_data import ERRORS_WORKBOOK_PATH

S = config.SHEETS
TODAY = pd.Timestamp("2026-12-12")            # fixed "today" so results never depend on the real date
TMP = Path(tempfile.mkdtemp(prefix="stock_test_"))
results = {"pass": 0, "fail": 0}


def check(name, condition):
    results["pass" if condition else "fail"] += 1
    print(f"  [{'PASS' if condition else 'FAIL'}] {name}")


def run(path):
    data = loader.load_all(path)
    return data, validator.validate_all(data, today=TODAY)


def make_copy(source, mutate=None, name="copy.xlsx"):
    target = TMP / name
    shutil.copy2(source, target)
    if mutate:
        wb = load_workbook(target)
        mutate(wb)
        wb.save(target)
    return target


def next_row(ws):
    row = 2
    while ws.cell(row, 1).value is not None:
        row += 1
    return row


def add_sale(wb, sid, date, cust, pid, qty, price, paid, ptype="Cash"):
    ws = wb[S["sales"]]
    r = next_row(ws)
    for col, v in zip("ABCDEFHI", (sid, date, cust, pid, qty, price, paid, ptype)):
        ws[f"{col}{r}"] = v


def add_purchase(wb, pid_row, date, sup, pid, qty, cost, paid, inv="INV-T"):
    ws = wb[S["purchases"]]
    r = next_row(ws)
    for col, v in zip("ABCDEFHI", (pid_row, date, sup, pid, qty, cost, paid, inv)):
        ws[f"{col}{r}"] = v


def add_test_product(wb, opening=0):
    ws = wb[S["products"]]
    r = next_row(ws)
    for col, v in zip("ABCDEFGHIJK", ("P900", "Test Item", "Hardware Tools", "Test", "Piece",
                                      opening, 100, 150, 5, "SUP001", "Active")):
        ws[f"{col}{r}"] = v


def rules_for(result, record_id):
    iss = result.issues
    return set(iss[iss.Record_ID == record_id].Rule) if len(iss) else set()


# --------------------------------------------------------------------------------------
def test_clean_workbook():
    print("\n== 1. Clean workbook passes with no issues ==")
    data, res = run(config.WORKBOOK_PATH)
    check(f"0 errors and 0 warnings (found {res.error_count} / {res.warning_count})",
          res.error_count == 0 and res.warning_count == 0)
    check("Every row accepted", (res.summary.Rejected == 0).all())
    check("Totals recalculated by Python (Total_Amount == Quantity x Unit_Price)",
          ((data["sales"].Quantity * data["sales"].Unit_Price) == data["sales"].Total_Amount).all())
    check("Excel_Row column present, first data row is 2", data["sales"].Excel_Row.iloc[0] == 2)
    check("Settings typed correctly (VAT 13.0, negative stock not allowed)",
          data["settings"]["VAT_Rate"] == 13.0 and data["settings"]["Allow_Negative_Stock"] is False)


def test_planted_errors():
    print("\n== 2. Every planted mistake is caught ==")
    if not ERRORS_WORKBOOK_PATH.exists():
        check("Errors workbook exists (run: python -m src.sample_data --errors --force)", False)
        return
    path = make_copy(ERRORS_WORKBOOK_PATH, name="errors_copy.xlsx")
    data, res = run(path)
    expected = {
        ("SAL-0010", "DUPLICATE_ID", "ERROR"), ("SAL-9001", "OVERSELL", "ERROR"),
        ("SAL-9002", "INVALID_QUANTITY", "ERROR"), ("SAL-9003", "UNKNOWN_PRODUCT", "ERROR"),
        ("SAL-9004", "UNKNOWN_CUSTOMER", "ERROR"), ("SAL-9005", "OVERPAID", "ERROR"),
        ("SAL-9006", "INVALID_DATE", "ERROR"), ("SAL-9007", "CREDIT_LIMIT", "WARNING"),
        ("PUR-0005", "DUPLICATE_ID", "ERROR"), ("PUR-9001", "UNKNOWN_PRODUCT", "ERROR"),
        ("PUR-9002", "UNKNOWN_SUPPLIER", "ERROR"), ("PUR-9003", "INVALID_QUANTITY", "ERROR"),
        ("PUR-9004", "OVERPAID", "ERROR"), ("CPAY-9001", "UNKNOWN_CUSTOMER", "ERROR"),
        ("CPAY-9002", "INVALID_AMOUNT", "ERROR"),
    }
    found = set(zip(res.issues.Record_ID, res.issues.Rule, res.issues.Severity))
    for rec_id, rule, sev in sorted(expected):
        check(f"{rec_id:<10} {rule:<18} {sev}", (rec_id, rule, sev) in found)
    check("Rejected rows: 7 sales, 5 purchases, 2 customer payments",
          res.summary.set_index("Sheet").Rejected[[S["sales"], S["purchases"], S["customer_payments"]]].tolist() == [7, 5, 2])

    clean_data, _ = run(config.WORKBOOK_PATH)
    check("Rejected rows are removed from the clean data (sales: only SAL-9007 extra)",
          len(res.clean["sales"]) == len(clean_data["sales"]) + 1
          and len(res.clean["purchases"]) == len(clean_data["purchases"]))

    wb = load_workbook(ERRORS_WORKBOOK_PATH)
    right_row = True
    for rec in res.issues.to_dict("records"):
        if rec["Record_ID"] != "(blank)":
            right_row &= wb[rec["Sheet"]].cell(rec["Excel_Row"], 1).value == rec["Record_ID"]
    check("Every issue points to the correct Excel row", right_row)


def test_stock_rules():
    print("\n== 3. Stock rules (oversell prevention) ==")
    src = config.WORKBOOK_PATH

    def same_day_ok(wb):
        add_test_product(wb)
        add_purchase(wb, "PUR-T1", pd.Timestamp("2026-12-10"), "SUP001", "P900", 10, 100, 1000)
        add_sale(wb, "SAL-T1", pd.Timestamp("2026-12-10"), "WALKIN", "P900", 10, 150, 1500)
    _, res = run(make_copy(src, same_day_ok))
    check("Buy 10 and sell 10 on the SAME day is allowed", res.error_count == 0)

    def sell_before_buy(wb):
        add_test_product(wb)
        add_sale(wb, "SAL-T1", pd.Timestamp("2026-12-09"), "WALKIN", "P900", 5, 150, 750)
        add_purchase(wb, "PUR-T1", pd.Timestamp("2026-12-10"), "SUP001", "P900", 10, 100, 1000)
    _, res = run(make_copy(src, sell_before_buy))
    check("Selling BEFORE the stock arrives is rejected (date order matters)",
          "OVERSELL" in rules_for(res, "SAL-T1"))

    def rejected_sale_keeps_stock(wb):
        add_test_product(wb)
        add_purchase(wb, "PUR-T1", pd.Timestamp("2026-12-09"), "SUP001", "P900", 10, 100, 1000)
        add_sale(wb, "SAL-T1", pd.Timestamp("2026-12-10"), "WALKIN", "P900", 15, 150, 2250)
        add_sale(wb, "SAL-T2", pd.Timestamp("2026-12-10"), "WALKIN", "P900", 10, 150, 1500)
    _, res = run(make_copy(src, rejected_sale_keeps_stock))
    check("A rejected sale does not use up stock (next valid sale still accepted)",
          "OVERSELL" in rules_for(res, "SAL-T1") and not rules_for(res, "SAL-T2"))

    def allow_negative(wb):
        add_test_product(wb)
        add_sale(wb, "SAL-T1", pd.Timestamp("2026-12-10"), "WALKIN", "P900", 5, 150, 750)
        ws = wb[S["settings"]]
        for r in range(2, 12):
            if ws.cell(r, 1).value == "Allow_Negative_Stock":
                ws.cell(r, 2).value = "Yes"
    _, res = run(make_copy(src, allow_negative))
    check("Allow_Negative_Stock = Yes switches the oversell block off", "OVERSELL" not in rules_for(res, "SAL-T1"))


def test_data_quality():
    print("\n== 4. Messy-data handling ==")
    src = config.WORKBOOK_PATH

    def messy(wb):
        add_test_product(wb, opening=50)
        add_sale(wb, "  SAL-T1 ", pd.Timestamp("2026-12-10"), " WALKIN", " P900 ", "10", "150", 1500)   # spaces, numbers as text
    _, res = run(make_copy(src, messy))
    check("Extra spaces in IDs and numbers typed as text are accepted", res.error_count == 0)

    def future(wb):
        add_test_product(wb, opening=50)
        add_sale(wb, "SAL-T1", pd.Timestamp("2027-06-01"), "WALKIN", "P900", 1, 150, 150)
    _, res = run(make_copy(src, future))
    check("A date in the future is rejected", "FUTURE_DATE" in rules_for(res, "SAL-T1"))

    def missing_id(wb):
        add_test_product(wb, opening=50)
        add_sale(wb, None, pd.Timestamp("2026-12-10"), "WALKIN", "P900", 1, 150, 150)
    _, res = run(make_copy(src, missing_id))
    check("A row with no Sale_ID is rejected", "MISSING_ID" in rules_for(res, "(blank)"))

    def wrong_type(wb):
        add_test_product(wb, opening=50)
        add_sale(wb, "SAL-T1", pd.Timestamp("2026-12-10"), "CUS004", "P900", 2, 150, 0, "Cash")
    _, res = run(make_copy(src, wrong_type))
    check("Payment_Type that contradicts the amounts gives a WARNING (not an error)",
          rules_for(res, "SAL-T1") == {"PAYMENT_TYPE"} and res.error_count == 0)

    def duplicate_product(wb):
        add_test_product(wb)
        add_test_product(wb)
    _, res = run(make_copy(src, duplicate_product))
    check("Duplicate Product_ID in Product_Master is rejected", "DUPLICATE_ID" in rules_for(res, "P900"))


def test_loader_failures():
    print("\n== 5. Loader fails with clear messages ==")
    src = config.WORKBOOK_PATH
    try:
        loader.load_all(TMP / "nope.xlsx")
        check("Missing file raises WorkbookError", False)
    except loader.WorkbookError as exc:
        check(f"Missing file raises WorkbookError ({exc})", "not found" in str(exc))

    path = make_copy(src, lambda wb: wb.remove(wb[S["sales"]]), name="nosheet.xlsx")
    try:
        loader.load_all(path)
        check("Missing sheet raises WorkbookError", False)
    except loader.WorkbookError as exc:
        check(f"Missing sheet raises WorkbookError ({exc})", "Sales" in str(exc))

    def rename_col(wb):
        wb[S["sales"]]["E1"] = "Qty"
    path = make_copy(src, rename_col, name="nocol.xlsx")
    try:
        loader.load_all(path)
        check("Renamed column raises WorkbookError", False)
    except loader.WorkbookError as exc:
        check(f"Renamed column raises WorkbookError ({exc})", "Quantity" in str(exc))

    junk = TMP / "junk.xlsx"
    junk.write_text("this is not an excel file")
    try:
        loader.load_all(junk)
        check("Corrupt file raises WorkbookError", False)
    except loader.WorkbookError:
        check("Corrupt file raises WorkbookError (no crash)", True)


def test_errors_sheet_and_backup():
    print("\n== 6. Errors sheet and backup ==")
    path = make_copy(ERRORS_WORKBOOK_PATH if ERRORS_WORKBOOK_PATH.exists() else config.WORKBOOK_PATH,
                     name="writer_test.xlsx")
    original = load_workbook(path)
    n_validations = len(original[S["sales"]].data_validations.dataValidation)
    _, res = run(path)

    excel_writer.write_errors_sheet(path, res.issues)
    excel_writer.write_errors_sheet(path, res.issues)             # run twice: must not duplicate
    wb = load_workbook(path)
    check("Errors sheet exists exactly once", wb.sheetnames.count(config.ERRORS_SHEET) == 1)
    ws = wb[config.ERRORS_SHEET]
    rows = sum(1 for r in ws.iter_rows(min_row=2, max_col=1) if r[0].value)
    check(f"Errors sheet lists every issue ({rows} rows = {len(res.issues)} issues)", rows == len(res.issues))
    check("Formulas survive the save (Sales!G2)", str(wb[S["sales"]]["G2"].value).startswith("="))
    check("Dropdowns survive the save", len(wb[S["sales"]].data_validations.dataValidation) == n_validations)
    check("All 10 original sheets still present", set(original.sheetnames) <= set(wb.sheetnames))

    clean_path = make_copy(config.WORKBOOK_PATH, name="clean_writer.xlsx")
    _, res_clean = run(clean_path)
    excel_writer.write_errors_sheet(clean_path, res_clean.issues)
    ws = load_workbook(clean_path)[config.ERRORS_SHEET]
    check("Clean run writes an 'OK - no problems' line", ws["A2"].value == "OK")

    config.BACKUP_DIR = TMP / "backups"                            # keep test backups out of your folder
    made = backup.create_backup(path)
    check("Backup file created and identical to the original",
          made is not None and made.exists() and made.read_bytes() == path.read_bytes())
    check("Backup of a missing file returns None instead of crashing", backup.create_backup(TMP / "ghost.xlsx") is None)


if __name__ == "__main__":
    try:
        test_clean_workbook()
        test_planted_errors()
        test_stock_rules()
        test_data_quality()
        test_loader_failures()
        test_errors_sheet_and_backup()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print(f"\nRESULT: {results['pass']} passed, {results['fail']} failed")
    sys.exit(1 if results["fail"] else 0)