"""apply_phase9.py - one-time upgrade script for Phase 9.

What it does (and nothing else):
  1. Edits 7 files you already have (config, backup, loader, validator, balances, sample_data,
     excel_writer) - the Opening_Balance feature, the blank template, STOCK_SYSTEM_HOME, safer backups.
  2. Creates / replaces: main.py, run.bat, run_tests.py, README.md, DEMO_SCRIPT.md, requirements.txt,
     .gitignore, tests/test_phase9.py.

It is ALL-OR-NOTHING: if any edit does not fit your file exactly, it stops, changes NOTHING and tells you
which edit failed. Before it changes a file, the old copy is saved in backups/phase9_before/.
Running it a second time is harmless ("already applied").

Run it from the stock_system folder:   python apply_phase9.py
"""
import sys
from pathlib import Path

# ----------------------------------------------------------------------------------------------
# EDITS TO EXISTING FILES.   ("replace", old, new)   or   ("between", start_marker, end_marker, new)
# ----------------------------------------------------------------------------------------------
PATCHES = {
    "src/config.py": [
        ("replace", r'''from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent''', r'''import os
from pathlib import Path

# Normally the project folder. run_tests.py sets STOCK_SYSTEM_HOME to a temporary folder, so the
# tests can never touch your real data, backups, logs or reports.
BASE_DIR = Path(os.environ.get("STOCK_SYSTEM_HOME") or Path(__file__).resolve().parent.parent)'''),
    ],

    "src/backup.py": [
        ("replace", r'''    _prune_old_backups(source)
    return destination''', r'''    prune_old_backups(source)
    return destination'''),
        ("replace", r'''def _prune_old_backups(source: Path) -> None:
    """Keep only the newest BACKUP_KEEP_COUNT backups of this workbook."""''', r'''def prune_old_backups(source: Path, keep: Optional[int] = None) -> None:
    """Keep only the newest `keep` backups of this workbook (default: BACKUP_KEEP_COUNT)."""
    keep = config.BACKUP_KEEP_COUNT if keep is None else keep'''),
        ("replace", r'''    excess = len(files) - config.BACKUP_KEEP_COUNT''', r'''    excess = len(files) - keep'''),
    ],

    "src/loader.py": [
        ("replace", r'''# Columns that hold IDs / codes / phone numbers.''', r'''# Columns that may be missing in older workbooks (they are then treated as empty).
# Opening_Balance = what the customer owed you / you owed the supplier on the day you started.
OPTIONAL_COLUMNS = {"customers": ["Opening_Balance"], "suppliers": ["Opening_Balance"]}

# Columns that hold IDs / codes / phone numbers.'''),
        ("replace", r'''        absent = [c for c in columns if c not in df.columns]
        if absent:
            raise WorkbookError(f"Sheet '{S[key]}' is missing column(s): {', '.join(absent)}")

        df = df[columns].copy()''', r'''        absent = [c for c in columns if c not in df.columns]
        if absent:
            raise WorkbookError(f"Sheet '{S[key]}' is missing column(s): {', '.join(absent)}")
        for optional in OPTIONAL_COLUMNS.get(key, []):
            if optional not in df.columns:
                df[optional] = float("nan")
        columns = columns + OPTIONAL_COLUMNS.get(key, [])

        df = df[columns].copy()'''),
    ],

    "src/validator.py": [
        ("replace", r'''def parse_date(value):''', r'''def as_numbers(series: pd.Series) -> pd.Series:
    """A whole column as numbers, read the same way as to_number() reads one cell ('1,500' -> 1500)."""
    return pd.to_numeric(series.map(to_number), errors="coerce")


def parse_date(value):'''),
        ("replace", r'''        if is_blank(rec["Supplier_Name"]):
            ck.error(rec["Excel_Row"], rid, "MISSING_VALUE", "Supplier_Name is empty")
    return ck.keep_valid(df)''', r'''        if is_blank(rec["Supplier_Name"]):
            ck.error(rec["Excel_Row"], rid, "MISSING_VALUE", "Supplier_Name is empty")
        ck.check_number(rec, "Opening_Balance", rid, "INVALID_AMOUNT", blank_ok=True)
    clean = ck.keep_valid(df)
    clean["Opening_Balance"] = as_numbers(clean["Opening_Balance"]).fillna(0.0)
    return clean'''),
        ("replace", r'''        ck.check_number(rec, "Credit_Limit", rid, "INVALID_AMOUNT", blank_ok=True)
    clean = ck.keep_valid(df)
    clean["Credit_Limit"] = pd.to_numeric(clean["Credit_Limit"], errors="coerce").fillna(0.0)''', r'''        ck.check_number(rec, "Credit_Limit", rid, "INVALID_AMOUNT", blank_ok=True)
        ck.check_number(rec, "Opening_Balance", rid, "INVALID_AMOUNT", blank_ok=True)
    clean = ck.keep_valid(df)
    clean["Credit_Limit"] = as_numbers(clean["Credit_Limit"]).fillna(0.0)
    clean["Opening_Balance"] = as_numbers(clean["Opening_Balance"]).fillna(0.0)'''),
        ("replace", r'''        clean[col] = pd.to_numeric(clean[col], errors="coerce").fillna(0.0)
    reorder = pd.to_numeric(clean["Reorder_Level"], errors="coerce")''', r'''        clean[col] = as_numbers(clean[col]).fillna(0.0)
    reorder = as_numbers(clean["Reorder_Level"])'''),
        ("replace", r'''            clean[col] = pd.to_numeric(clean[col], errors="coerce")
    if "Amount_Paid" in clean.columns:
        clean["Amount_Paid"] = clean["Amount_Paid"].fillna(0.0)
    return clean''', r'''            clean[col] = as_numbers(clean[col])
    if "Amount_Paid" in clean.columns:
        clean["Amount_Paid"] = clean["Amount_Paid"].fillna(0.0)
    if "Unit_Cost" in clean.columns:                      # purchases: the loader could not read '1,500' style text
        clean["Total_Cost"] = clean["Quantity"] * clean["Unit_Cost"]
    if "Unit_Price" in clean.columns:                     # sales
        clean["Total_Amount"] = clean["Quantity"] * clean["Unit_Price"]
    return clean'''),
        ("replace", r'''def _check_balances(charges, payments, limits, charge_sheet, payment_sheet, id_col, party_col, issues):
    """charges: rows with Total and Amount_Paid. payments: rows with Amount.
    Warns when a customer goes over their credit limit, or a payment is more than is owed."""''', r'''def _check_balances(charges, payments, limits, charge_sheet, payment_sheet, id_col, party_col, issues,
                    opening=None):
    """charges: rows with Total and Amount_Paid. payments: rows with Amount.
    opening = {party: opening balance}. Warns when a customer goes over their credit limit,
    or a payment is more than is owed."""'''),
        ("replace", r'''    balance = defaultdict(float)
    for date, kind, row, rid, party, amount in events:''', r'''    balance = defaultdict(float, opening or {})
    for date, kind, row, rid, party, amount in events:'''),
        ("replace", r'''    _check_balances(sales, cust_pay, limits, S["sales"], S["customer_payments"],
                    "Sale_ID", "Customer_ID", issues)
    _check_balances(purchases, sup_pay, {}, S["purchases"], S["supplier_payments"],
                    "Purchase_ID", "Supplier_ID", issues)''', r'''    _check_balances(sales, cust_pay, limits, S["sales"], S["customer_payments"],
                    "Sale_ID", "Customer_ID", issues,
                    opening=dict(zip(customers["Customer_ID"], customers["Opening_Balance"])))
    _check_balances(purchases, sup_pay, {}, S["purchases"], S["supplier_payments"],
                    "Purchase_ID", "Supplier_ID", issues,
                    opening=dict(zip(suppliers["Supplier_ID"], suppliers["Opening_Balance"])))'''),
    ],

    "src/balances.py": [
        ("replace", r'''from openpyxl.styles import Alignment, Font, PatternFill''', r'''from openpyxl.styles import Font, PatternFill'''),
        ("replace", r'''So  balance = total bought - total paid  always equals  (sum of open bills) - (advance).''', r'''An OPENING BALANCE (what the customer already owed you, or you owed the supplier, on the day you
started using this system) is the oldest open bill of all, dated on System_Start_Date.
So  balance = opening balance + total bought - total paid  always equals  (sum of open bills) - (advance).'''),
        ("replace", r'''CUSTOMER_COLUMNS = ["Customer_ID", "Customer_Name", "Phone", "Credit_Limit", "Total_Sales", "Total_Paid",''', r'''CUSTOMER_COLUMNS = ["Customer_ID", "Customer_Name", "Phone", "Credit_Limit", "Opening_Balance", "Total_Sales", "Total_Paid",'''),
        ("replace", r'''SUPPLIER_COLUMNS = ["Supplier_ID", "Supplier_Name", "Phone", "Total_Purchased", "Total_Paid",''', r'''SUPPLIER_COLUMNS = ["Supplier_ID", "Supplier_Name", "Phone", "Opening_Balance", "Total_Purchased", "Total_Paid",'''),
        ("replace", r'''MONEY_NAMES = {"Credit_Limit", "Total_Sales",''', r'''MONEY_NAMES = {"Credit_Limit", "Opening_Balance", "Total_Sales",'''),
        ("replace", r'''def _party_table(master, id_col, name_col, extra_cols, totals, ledger, last_charge, last_payment,
                 as_of, columns, charge_date_col, status_fn, limit_col=None):
    rows, bills = [], []
    for rec in master.to_dict("records"):
        pid = rec[id_col]
        total_charged, total_paid = totals.get(pid, (0.0, 0.0))
        balance = round(total_charged - total_paid, 2)''', r'''def _party_table(master, id_col, name_col, extra_cols, totals, ledger, last_charge, last_payment,
                 as_of, columns, charge_date_col, status_fn, limit_col=None, opening=None):
    rows, bills = [], []
    for rec in master.to_dict("records"):
        pid = rec[id_col]
        total_charged, total_paid = totals.get(pid, (0.0, 0.0))
        opening_amount = float((opening or {}).get(pid, 0.0))
        balance = round(opening_amount + total_charged - total_paid, 2)'''),
        ("replace", r'''        row = {id_col: pid, name_col: rec[name_col], "Phone": rec.get("Phone"),
               "Total_Paid": round(total_paid, 2),''', r'''        row = {id_col: pid, name_col: rec[name_col], "Phone": rec.get("Phone"),
               "Opening_Balance": round(opening_amount, 2), "Total_Paid": round(total_paid, 2),'''),
        ("replace", r'''def calculate_balances(clean: dict, as_of=None) -> BalanceResult:
    sales, purchases = clean["sales"], clean["purchases"]
    cust_pay, sup_pay = clean["customer_payments"], clean["supplier_payments"]
''', r'''def _opening_balances(master: pd.DataFrame, id_col: str) -> dict:
    """{party id: opening balance}. Older workbooks have no Opening_Balance column: then it is all zero."""
    if "Opening_Balance" not in master.columns:
        return {}
    amounts = pd.to_numeric(master["Opening_Balance"], errors="coerce").fillna(0.0)
    return {pid: float(a) for pid, a in zip(master[id_col], amounts) if a > TOL}


def calculate_balances(clean: dict, as_of=None, opening_date=None) -> BalanceResult:
    """opening_date = the day the opening balances belong to (System_Start_Date). If it is not
    given, the day before the first transaction is used."""
    sales, purchases = clean["sales"], clean["purchases"]
    cust_pay, sup_pay = clean["customer_payments"], clean["supplier_payments"]
'''),
        ("replace", r'''    as_of = pd.Timestamp(as_of).normalize()
''', r'''    as_of = pd.Timestamp(as_of).normalize()

    if opening_date is None:
        firsts = [df["Date"].min() for df in (sales, purchases, cust_pay, sup_pay) if len(df)]
        opening_date = (min(firsts) - pd.Timedelta(days=1)) if firsts else as_of
    opening_date = pd.Timestamp(opening_date).normalize()
    cust_opening = _opening_balances(clean["customers"], "Customer_ID")
    sup_opening = _opening_balances(clean["suppliers"], "Supplier_ID")
'''),
        ("replace", r'''    payments = [(r["Date"], r["Excel_Row"], r["Customer_ID"], r["Amount"]) for r in cust_pay.to_dict("records")]
    cust_ledger = _run_ledger(charges, payments)''', r'''    charges += [(opening_date, 0, "OPENING", cid, amount) for cid, amount in cust_opening.items()]
    payments = [(r["Date"], r["Excel_Row"], r["Customer_ID"], r["Amount"]) for r in cust_pay.to_dict("records")]
    cust_ledger = _run_ledger(charges, payments)'''),
        ("replace", r'''        as_of, CUSTOMER_COLUMNS, "Last_Sale_Date", _customer_status, limit_col=True)''', r'''        as_of, CUSTOMER_COLUMNS, "Last_Sale_Date", _customer_status, limit_col=True, opening=cust_opening)'''),
        ("replace", r'''    payments = [(r["Date"], r["Excel_Row"], r["Supplier_ID"], r["Amount"]) for r in sup_pay.to_dict("records")]
    sup_ledger = _run_ledger(charges, payments)''', r'''    charges += [(opening_date, 0, "OPENING", sid, amount) for sid, amount in sup_opening.items()]
    payments = [(r["Date"], r["Excel_Row"], r["Supplier_ID"], r["Amount"]) for r in sup_pay.to_dict("records")]
    sup_ledger = _run_ledger(charges, payments)'''),
        ("replace", r'''        as_of, SUPPLIER_COLUMNS, "Last_Purchase_Date", _supplier_status, limit_col=False)''', r'''        as_of, SUPPLIER_COLUMNS, "Last_Purchase_Date", _supplier_status, limit_col=False, opening=sup_opening)'''),
    ],

    "src/excel_writer.py": [
        ("between", "    last = len(stock) + 1\n    total_row = last + 1", '    ws["N1"] = "Written by Python on every run.', r'''    last = len(stock) + 1
    if stock.empty:
        ws.cell(row=2, column=1, value="No products yet. Add them in Product_Master, then run again.").font = \
            Font(name=FONT, italic=True, color="7F7F7F")
    else:
        total_row = last + 1
        ws.cell(row=total_row, column=1, value="TOTAL STOCK VALUE").font = Font(name=FONT, bold=True, size=10)
        value_col = [n for n, _, _ in STOCK_LAYOUT].index("Stock_Value") + 1
        letter = get_column_letter(value_col)
        total = ws.cell(row=total_row, column=value_col, value=f"=SUM({letter}2:{letter}{last})")
        total.font = Font(name=FONT, bold=True, size=10)
        total.number_format = "#,##0.00"

'''),
    ],

    "src/sample_data.py": [
        ("replace", r'''import argparse
import random
from datetime import date, timedelta
''', r'''import argparse
import random
from datetime import date, timedelta
from pathlib import Path
'''),
        ("replace", r'''Run from the project root (venv active):
    python -m src.sample_data --force      -> clean workbook   (data/stock_system.xlsx)
    python -m src.sample_data --errors     -> workbook with deliberately planted mistakes
                                              (data/stock_system_with_errors.xlsx)''', r'''Run from the project root (venv active):
    python -m src.sample_data --force      -> clean sample workbook   (data/stock_system.xlsx)
    python -m src.sample_data --errors     -> sample workbook with deliberately planted mistakes
                                              (data/stock_system_with_errors.xlsx)
    python -m src.sample_data --blank      -> EMPTY template for a real shop (add --output PATH
                                              to save it somewhere else, --force to overwrite)'''),
        ("replace", r'''def build_workbook(data: dict) -> Workbook:
    S = config.SHEETS
    wb = Workbook()
    INPUT_TAB, OUTPUT_TAB = "1F4E78", "7F7F7F"
''', r'''def blank_data() -> dict:
    """No transactions at all: the starting point for a real shop."""
    return {"purchases": [], "sales": [], "customer_payments": [], "supplier_payments": []}


def blank_settings() -> list:
    rows = [list(r) for r in SETTINGS]
    rows[0] = ["Shop_Name", "My Hardware Shop", "Type your shop name here"]
    rows[6] = ["System_Start_Date", date.today(), "The day you start using this system (opening stock and balances are as of this day)"]
    return [tuple(r) for r in rows]


def format_date_column(ws, column: str = "B") -> None:
    """Dates typed in new rows show as yyyy-mm-dd (rows 2 to MAX_ROW)."""
    for r in range(2, MAX_ROW + 1):
        ws[f"{column}{r}"].number_format = DATE_FMT


def build_workbook(data: dict, blank: bool = False) -> Workbook:
    """blank=True builds the empty template for a real shop (no products, no transactions)."""
    S = config.SHEETS
    wb = Workbook()
    INPUT_TAB, OUTPUT_TAB = "1F4E78", "7F7F7F"
    products = [] if blank else PRODUCTS
    suppliers = [] if blank else SUPPLIERS
    customers = CUSTOMERS[:1] if blank else CUSTOMERS            # blank: only WALKIN
    settings_rows = blank_settings() if blank else SETTINGS
'''),
        ("replace", r'''write_sheet(ws, cols, [list(p) + ["Active"] for p in PRODUCTS], INPUT_TAB)''', r'''write_sheet(ws, cols, [list(p) + ["Active"] for p in products], INPUT_TAB)'''),
        ("replace", r'''            ("Balance_Due", 14, WHOLE_MONEY, "auto")]
    write_sheet(ws, cols, [list(c) for c in CUSTOMERS], INPUT_TAB)
    add_number_validation(ws, f"F2:F{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid", "Must be 0 or more.")''', r'''            ("Balance_Due", 14, WHOLE_MONEY, "auto"), ("Opening_Balance", 16, WHOLE_MONEY, "input")]
    write_sheet(ws, cols, [list(c) for c in customers], INPUT_TAB)
    add_number_validation(ws, f"F2:F{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid", "Must be 0 or more.")
    add_number_validation(ws, f"J2:J{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid",
                          "Opening_Balance = what this customer already owed you on the start day. 0 or more.")'''),
        ("replace", r'''            ("Total_Paid", 14, WHOLE_MONEY, "auto"), ("Balance_Payable", 16, WHOLE_MONEY, "auto")]
    write_sheet(ws, cols, [list(s) for s in SUPPLIERS], INPUT_TAB)''', r'''            ("Total_Paid", 14, WHOLE_MONEY, "auto"), ("Balance_Payable", 16, WHOLE_MONEY, "auto"),
            ("Opening_Balance", 16, WHOLE_MONEY, "input")]
    write_sheet(ws, cols, [list(s) for s in suppliers], INPUT_TAB)
    add_number_validation(ws, f"I2:I{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid",
                          "Opening_Balance = what you already owed this supplier on the start day. 0 or more.")'''),
        ("replace", r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Suppliers!$A$2:$A${MAX_ROW}",
                        "Unknown supplier", "Pick a Supplier_ID from the Suppliers sheet.")
    add_list_validation(ws, f"D2:D{MAX_ROW}", f"=Product_Master!$A$2:$A${MAX_ROW}",''', r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Suppliers!$A$2:$A${MAX_ROW}",
                        "Unknown supplier", "Pick a Supplier_ID from the Suppliers sheet.")
    add_list_validation(ws, f"D2:D{MAX_ROW}", f"=Product_Master!$A$2:$A${MAX_ROW}",'''),
        ("replace", r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Customers!$A$2:$A${MAX_ROW}",
                        "Unknown customer", "Pick a Customer_ID (use WALKIN for cash customers).")''', r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Customers!$A$2:$A${MAX_ROW}",
                        "Unknown customer", "Pick a Customer_ID (use WALKIN for cash customers).")'''),
        ("replace", r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Customers!$A$2:$A${MAX_ROW}",
                        "Unknown customer", "Pick a Customer_ID from the Customers sheet.")''', r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Customers!$A$2:$A${MAX_ROW}",
                        "Unknown customer", "Pick a Customer_ID from the Customers sheet.")'''),
        ("replace", r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Suppliers!$A$2:$A${MAX_ROW}",
                        "Unknown supplier", "Pick a Supplier_ID from the Suppliers sheet.")
    add_list_validation(ws, f"E2:E{MAX_ROW}", '"Cash,eSewa,Khalti,Bank,Cheque"', "Invalid method",''', r'''    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Suppliers!$A$2:$A${MAX_ROW}",
                        "Unknown supplier", "Pick a Supplier_ID from the Suppliers sheet.")
    add_list_validation(ws, f"E2:E{MAX_ROW}", '"Cash,eSewa,Khalti,Bank,Cheque"', "Invalid method",'''),
        ("replace", r'''    for r, (k, v, desc) in enumerate(SETTINGS, start=2):''', r'''    for r, (k, v, desc) in enumerate(settings_rows, start=2):'''),
        ("between", "    legend = [\n", "    for i, line in enumerate(legend, start=2):", r'''    if blank:
        legend = [
            "Blue header = you type here.  Gray header = filled automatically, do not type there.",
            "START HERE:",
            "  1. Settings (this sheet): type your shop name in B2 and the day you start in System_Start_Date.",
            "  2. Suppliers: add your suppliers (SUP001, SUP002 ...). Opening_Balance = what you owe them today.",
            "  3. Product_Master: add every product with Opening_Stock and Opening_Cost (the stock you have today).",
            "  4. Customers: add customers who buy on credit. Opening_Balance = what they owe you today.",
            "EVERY DAY: add rows under the last row of Purchases, Sales, Customer_Payments, Supplier_Payments.",
            "Dates are YYYY-MM-DD, e.g. 2026-12-01. IDs must be unique (SAL-0001, SAL-0002 ...).",
            "Use WALKIN as Customer_ID for ordinary cash customers. Formulas and dropdowns go down to row 2000.",
            "When you finish typing: SAVE and CLOSE Excel, then double-click run.bat.",
        ]
    else:
        legend = [
            "Blue header  = you type here (purchases, sales, payments, masters).",
            "Gray header  = filled automatically (Excel formula or Python). Do not type.",
            "Dates are YYYY-MM-DD, e.g. 2026-12-01. IDs must be unique (SAL-0001, SAL-0002 ...).",
            "Use WALKIN as Customer_ID for ordinary cash customers.",
            "Add new rows directly under the last row. Formulas and dropdowns go down to row 2000.",
            "After entering data: close Excel, then run  python main.py  (or double-click run.bat).",
            "Opening_Balance (Customers / Suppliers) = what was already owed on the start day. Blank = 0.",
            "Every row in the sample data is FICTIONAL (names, phone numbers, PAN numbers, prices).",
        ]
'''),
        ("between", "def main() -> None:", 'if __name__ == "__main__":', r'''def main() -> None:
    parser = argparse.ArgumentParser(description="Build the stock workbook (sample data, errors demo, or blank template).")
    kind = parser.add_mutually_exclusive_group()
    kind.add_argument("--errors", action="store_true",
                      help="sample data with deliberately planted mistakes (stock_system_with_errors.xlsx)")
    kind.add_argument("--blank", action="store_true",
                      help="EMPTY template for a real shop: no products, no transactions")
    parser.add_argument("--force", action="store_true", help="overwrite an existing workbook")
    parser.add_argument("--output", default=None, help="save to this path instead of the default")
    args = parser.parse_args()

    config.ensure_folders()
    default_path = ERRORS_WORKBOOK_PATH if args.errors else config.WORKBOOK_PATH
    out_path = Path(args.output) if args.output else default_path

    if out_path.exists() and not args.force:
        log.error("%s already exists. Nothing was changed. Use --force to overwrite it "
                  "(this DELETES whatever is in that file).", out_path.name)
        return

    data = blank_data() if args.blank else simulate()
    if args.errors:
        notes = plant_errors(data)
        header = ("Planted errors in stock_system_with_errors.xlsx\n"
                  "Phase 4 validator must catch every row below.\n" + "-" * 100 + "\n")
        PLANTED_ERRORS_FILE.write_text(header + "\n".join(notes) + "\n", encoding="utf-8")
        log.info("Planted %d errors. Checklist saved to %s", len(notes), PLANTED_ERRORS_FILE.name)

    wb = build_workbook(data, blank=args.blank)
    try:
        wb.save(out_path)
    except PermissionError:
        log.error("Cannot save %s. Close it in Excel and run again.", out_path.name)
        return

    log.info("Workbook created: %s", out_path)
    if args.blank:
        log.info("Blank template ready. Open it, follow the START HERE steps in the Settings sheet, "
                 "then double-click run.bat.")
        return
    log.info("Products: %d | Suppliers: %d | Customers: %d", len(PRODUCTS), len(SUPPLIERS), len(CUSTOMERS))
    log.info("Purchases: %d | Sales: %d | Customer payments: %d | Supplier payments: %d",
             len(data["purchases"]), len(data["sales"]),
             len(data["customer_payments"]), len(data["supplier_payments"]))


'''),
    ],
}

# ----------------------------------------------------------------------------------------------
# NEW FILES (main.py is replaced completely)
# ----------------------------------------------------------------------------------------------
NEW_FILES = {
    "main.py": r'''"""Entry point. Pipeline so far:
backup -> load -> validate -> calculate -> sales reports -> credit / payables -> charts + dashboard
-> write results.

Usage:
    python main.py                                          (uses data/stock_system.xlsx)
    python main.py --file data/stock_system_with_errors.xlsx
    python main.py --date 2026-12-10                        (reports around this date)
    python main.py --open                                   (open the workbook in Excel afterwards)
By default the reports are built around the most recent day that has a sale.
Windows: double-click run.bat to do the same without typing.
"""
import argparse
import os
import sys
from pathlib import Path

import pandas as pd

from src import (backup, balances, calculator, charts, config, dashboard, excel_writer, loader, reports,
                 validator)
from src.logger_setup import get_logger

log = get_logger("main")


def main() -> int:
    parser = argparse.ArgumentParser(description="Smart Stock Management System")
    parser.add_argument("--file", default=str(config.WORKBOOK_PATH), help="path of the workbook to process")
    parser.add_argument("--date", default=None, help="report date, YYYY-MM-DD (default: latest day with a sale)")
    parser.add_argument("--open", action="store_true", help="open the workbook in Excel when the run is finished")
    args = parser.parse_args()
    path = Path(args.file).resolve()

    anchor = None
    if args.date:
        try:
            anchor = pd.to_datetime(args.date, format="%Y-%m-%d")
        except ValueError:
            log.error("Invalid --date %r. Use the format YYYY-MM-DD, for example 2026-12-10.", args.date)
            return 1

    log.info("=== Stock system run started: %s ===", path.name)
    config.ensure_folders()

    # 1) Backup first, always
    if backup.create_backup(path) is None:
        log.error("Run stopped: backup failed.")
        return 1

    # 2) Load
    try:
        data = loader.load_all(path)
    except loader.WorkbookError as exc:
        log.error("Run stopped: %s", exc)
        return 1

    backup.prune_old_backups(path, data["settings"]["Backup_Keep_Count"])    # keep as many as Settings says

    # 3) Validate
    result = validator.validate_all(data)
    print("\nVALIDATION SUMMARY")
    print(result.summary.to_string(index=False))
    rejected_rows = int(result.summary["Rejected"].sum())
    print(f"\n{result.error_count} error(s) in {rejected_rows} rejected row(s), "
          f"{result.warning_count} warning(s)")
    if rejected_rows:
        print("NOTE: rejected rows are left out of every number below. Fix them in Excel (see the Errors sheet).")

    # 4) Calculate stock, cost and profit from the accepted rows only
    calc = calculator.calculate(result.clean)
    _print_report(calc, result.settings)

    # 5) Daily / weekly / monthly sales reports (Excel files in the reports folder)
    run = reports.generate_reports(calc, result.clean, result.settings, anchor=anchor)
    _print_reports(run, result.settings)

    # 6) Customer credit and supplier payables
    bal = balances.calculate_balances(result.clean, opening_date=result.settings.get("System_Start_Date"))
    try:
        credit_file = balances.write_credit_report(bal, result.settings)
    except PermissionError:
        credit_file = None
        log.error("Could not save the credit report - close it in Excel and run again.")
    _print_balances(bal, result.settings, credit_file)

    # 7) Charts (PNG files) and the Dashboard sheet
    chart_data = charts.build_chart_data(calc, result.clean, result.settings, bal, run.reports)
    images = charts.generate_charts(chart_data)
    dash = dashboard.build_dashboard(calc, result.clean, result.settings, run.reports, bal, images)
    print(f"DASHBOARD: {len(images)} of 6 charts drawn (reports/charts/). Open the Dashboard sheet in Excel.\n")

    # 8) Write the output sheets back into the workbook
    try:
        excel_writer.write_results(path, result.issues, calc.stock, bal.customers, bal.suppliers, dash)
    except PermissionError:
        log.error("Could not write results: close %s in Excel and run again.", path.name)
        return 1

    log.info("=== Run finished ===")
    if args.open:
        _open_workbook(path)
    return 0


def _open_workbook(path: Path) -> None:
    """Open the workbook in Excel (Windows only; elsewhere just say where it is)."""
    opener = getattr(os, "startfile", None)
    if opener is None:
        log.info("Open %s yourself (automatic opening works on Windows only).", path)
        return
    try:
        opener(str(path))
    except OSError as exc:
        log.warning("Could not open %s automatically: %s", path.name, exc)


def _print_report(calc, settings) -> None:
    money = settings["Currency"]
    k = calc.kpis
    print("\nSTOCK ALERTS (LOW / OUT)")
    alerts = calc.stock[calc.stock["Status"] != "OK"]
    if alerts.empty:
        print("  Nothing is low. All products are above their reorder level.")
    else:
        print(alerts[["Product_ID", "Product_Name", "Current_Stock", "Unit", "Reorder_Level", "Status"]]
              .to_string(index=False))

    print("\nHEADLINE NUMBERS (excluding VAT)")
    print(f"  Stock value now        : {money} {k['total_stock_value']:>14,.2f}")
    print(f"  Total sales            : {money} {k['total_sales']:>14,.2f}")
    print(f"  Cost of goods sold     : {money} {k['total_cogs']:>14,.2f}")
    print(f"  Estimated gross profit : {money} {k['gross_profit']:>14,.2f}  ({k['margin_pct']:.1f}% margin)")

    print("\nTOP 5 PRODUCTS BY ESTIMATED GROSS PROFIT")
    top = calc.profit_by_product.head(5)
    if top.empty:
        print("  No sales yet.")
    else:
        print(top[["Product_ID", "Product_Name", "Qty_Sold", "Sales", "Gross_Profit", "Margin_Pct"]]
              .to_string(index=False))


def _print_reports(run, settings) -> None:
    money = settings["Currency"]
    print("\nSALES REPORTS")
    for r in run.reports:
        k = r.kpis
        period = f"{r.start:%Y-%m-%d}" if r.kind == "daily" else f"{r.start:%Y-%m-%d} to {r.end:%Y-%m-%d}"
        print(f"  {r.kind.capitalize():<8} {period:<25} {k['Transactions']:>4} sales | "
              f"{money} {k['Total_Sales']:>12,.0f} | profit {money} {k['Gross_Profit']:>10,.0f}")
    for path in run.files:
        print(f"    saved: reports/{path.name}")
    for path in run.failed:
        print(f"    NOT saved (file is open in Excel?): reports/{path.name}")
    print()


def _print_balances(bal, settings, credit_file) -> None:
    money, k = settings["Currency"], bal.kpis
    print(f"CREDIT AND PAYABLES (as at {bal.as_of:%Y-%m-%d})")
    print(f"  Customers owe you        : {money} {k['total_receivable']:>14,.2f}  ({k['customers_owing']} customers)")
    print(f"     older than {config.CREDIT_DAYS} days     : {money} {k['receivable_overdue']:>14,.2f}")
    print(f"  You owe suppliers        : {money} {k['total_payable']:>14,.2f}  ({k['suppliers_owed']} suppliers)")
    print(f"     older than {config.CREDIT_DAYS} days     : {money} {k['payable_overdue']:>14,.2f}")

    over = bal.customers[bal.customers["Status"].str.contains("OVER LIMIT")]
    print("\nCUSTOMERS OVER THEIR CREDIT LIMIT")
    if over.empty:
        print("  None.")
    else:
        print(over[["Customer_ID", "Customer_Name", "Balance_Due", "Credit_Limit"]].to_string(index=False))

    owing = bal.customers[bal.customers["Balance_Due"] > 0.005].copy()
    print("\nCHASE FIRST: OLDEST UNPAID CREDIT (top 5)")
    if owing.empty:
        print("  Nobody owes you anything.")
    else:
        owing["_d"] = owing["Days_Outstanding"].fillna(-1)
        top = owing.sort_values("_d", ascending=False).head(5)
        print(top[["Customer_ID", "Customer_Name", "Phone", "Balance_Due", "Oldest_Unpaid_Date",
                   "Days_Outstanding", "Status"]].to_string(index=False))
    if credit_file is not None:
        print(f"\n  saved: reports/{credit_file.name}")
    print()


if __name__ == "__main__":
    sys.exit(main())
''',
    "run.bat": r'''@echo off
rem ---------------------------------------------------------------------------
rem  Smart Stock Management System - double-click this file to run everything.
rem    run.bat                         uses data\stock_system.xlsx
rem    run.bat --file data\my_shop.xlsx   uses another workbook
rem    run.bat --date 2026-12-10       reports for another day
rem  Close the workbook in Excel BEFORE running (Python must be able to save it).
rem ---------------------------------------------------------------------------
cd /d "%~dp0"

if not exist "venv\Scripts\python.exe" (
    echo The Python environment was not found.
    echo Open README.md and follow "First-time setup", then try again.
    echo.
    pause
    exit /b 1
)

echo Close the workbook in Excel first if it is open.
echo Running... (the first run can take a little longer)
echo.

"venv\Scripts\python.exe" main.py --open %*

if errorlevel 1 (
    echo.
    echo *** The run stopped because of a problem. Read the message above. ***
    echo *** More detail: logs\app.log ***
) else (
    echo.
    echo Finished. Your reports are in the "reports" folder.
)
echo.
pause
''',
    "run_tests.py": r'''"""Runs ALL the tests in one go and prints a single summary.

    python run_tests.py

The tests run inside a temporary folder (STOCK_SYSTEM_HOME) with their own freshly built sample
workbooks, so your real data, backups, logs and reports are never touched or overwritten.
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
RESULT_RE = re.compile(r"RESULT: (\d+) passed, (\d+) failed")


def parse_result(text: str):
    """(passed, failed) from the LAST 'RESULT: x passed, y failed' line, or None if there is none."""
    matches = RESULT_RE.findall(text)
    return (int(matches[-1][0]), int(matches[-1][1])) if matches else None


def _run(args: list, env: dict) -> subprocess.CompletedProcess:
    return subprocess.run(args, cwd=ROOT, env=env, capture_output=True, text=True)


def main() -> int:
    tests = sorted((ROOT / "tests").glob("test_phase*.py"))
    home = Path(tempfile.mkdtemp(prefix="stock_tests_"))
    env = dict(os.environ, STOCK_SYSTEM_HOME=str(home), PYTHONUTF8="1")
    total_passed = total_failed = crashed = 0
    started = time.time()

    print("Running all tests in an isolated temporary folder (your own data is not touched).\n")
    try:
        for flags in (["--force"], ["--errors", "--force"]):
            proc = _run([sys.executable, "-m", "src.sample_data", *flags], env)
            if proc.returncode != 0:
                print("Could not build the sample workbooks:\n", proc.stdout[-1500:], proc.stderr[-1500:])
                return 1

        print(f"  {'test file':<20}{'passed':>8}{'failed':>8}{'time':>9}   result")
        print("  " + "-" * 58)
        for test in tests:
            t0 = time.time()
            proc = _run([sys.executable, str(test)], env)
            result = parse_result(proc.stdout)
            seconds = time.time() - t0
            if result is None:
                crashed += 1
                print(f"  {test.name:<20}{'-':>8}{'-':>8}{seconds:>8.1f}s   CRASHED")
                print("      " + "\n      ".join((proc.stdout + proc.stderr).strip().splitlines()[-8:]))
                continue
            passed, failed = result
            total_passed += passed
            total_failed += failed
            print(f"  {test.name:<20}{passed:>8}{failed:>8}{seconds:>8.1f}s   {'OK' if not failed else 'FAILED'}")
            if failed:
                for line in proc.stdout.splitlines():
                    if "[FAIL]" in line:
                        print("      " + line.strip())
    finally:
        shutil.rmtree(home, ignore_errors=True)

    print("  " + "-" * 58)
    print(f"  {'TOTAL':<20}{total_passed:>8}{total_failed:>8}{time.time() - started:>8.1f}s")
    ok = total_failed == 0 and crashed == 0 and total_passed > 0
    print("\nALL TESTS PASSED" if ok else "\nSOME TESTS FAILED - read the lines marked [FAIL] / CRASHED above.")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
''',
    "README.md": r'''# Smart Stock Management and Automation System

A stock, sales, credit and reporting system for **hardware shops, wholesalers and distributors in Nepal**.
The shop owner types into **Excel**. **Python** checks the data, calculates everything and writes the
results back into Excel, plus daily / weekly / monthly reports and a printable dashboard.

Built with Python, Pandas, OpenPyXL and Matplotlib. Developed in VS Code on Windows.

---

## What it does

| | |
|---|---|
| **Products and stock** | Current stock, weighted-average cost, stock value, LOW / OUT alerts |
| **Purchases and sales** | Stock-in and stock-out records; a sale larger than the stock is **blocked** |
| **Estimated gross profit** | Per sale, per product, per category (excluding VAT) |
| **Customer credit (udhaar)** | Who owes what, credit limits, how old each unpaid bill is, who to chase first |
| **Supplier payables** | What you owe each supplier and how old it is |
| **Reports** | Daily, weekly (Sunday to Saturday) and monthly sales reports; credit report |
| **Dashboard** | 8 KPI cards, alert tables and 6 charts on one printable Excel sheet |
| **Safety** | Duplicate-ID and bad-data detection, automatic backup before every run, error log |

## How it works

```
 Excel workbook  --->  load  --->  validate  --->  calculate  --->  reports / charts  --->  Excel
 (you type)            read       reject bad      stock, cost,       daily/weekly/monthly     Stock_Summary,
                       sheets     rows, log       profit, credit     credit report, PNGs      Customers, Dashboard
```

* You edit only the **blue-header** columns. Python fills the **gray** ones.
* A row with a mistake is **rejected and listed on the `Errors` sheet** (with its row number). It is never
  silently changed or deleted.
* A **backup** of the workbook is made before every run (`backups/`).

## Folder structure

```
stock_system/
|-- data/            the workbook (stock_system.xlsx)
|-- backups/         automatic copies, one per run
|-- logs/            app.log (everything that was rejected or went wrong)
|-- reports/         daily_*.xlsx, weekly_*.xlsx, monthly_*.xlsx, credit_report_*.xlsx, charts/
|-- src/             config, loader, validator, calculator, reports, balances, charts, dashboard, ...
|-- tests/           test_phase3.py ... test_phase9.py
|-- main.py          runs everything
|-- run.bat          double-click launcher (Windows)
|-- run_tests.py     runs all tests in one command
`-- README.md, DEMO_SCRIPT.md, requirements.txt
```

---

## First-time setup (Windows + VS Code)

1. Install **Python 3.10 or newer** from python.org. Tick **"Add Python to PATH"**. Install **VS Code** and its Python extension.
2. Open the `stock_system` folder in VS Code, then **Terminal -> New Terminal** and run:

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

If PowerShell blocks the activation script, run once: `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`.
You should now see `(venv)` at the start of the prompt.

3. Build the **sample shop** and run everything:

```powershell
python -m src.sample_data --force
python main.py
```

4. Check that everything works:

```powershell
python run_tests.py
```

The last line should be `ALL TESTS PASSED`.

## Try the demo (sample data)

```powershell
python -m src.sample_data --force            # sample shop: 20 products, 3 months of sales
python -m src.sample_data --errors --force   # same shop with 15 deliberate mistakes
python main.py                               # clean workbook
python main.py --file data\stock_system_with_errors.xlsx   # look at the red Errors sheet
```

Then open `data\stock_system.xlsx` (tabs **Dashboard**, **Stock_Summary**, **Customers**) and the
files in `reports\`. See `DEMO_SCRIPT.md` for a 10-minute walkthrough for shop owners.

---

## Use it in a real shop

**Warning:** `--force` overwrites the file. Never use `--force` on a workbook that holds real data.

1. Create the blank template (replaces the sample workbook, or use `--output data\my_shop.xlsx`):

```powershell
python -m src.sample_data --blank --force
```

2. Open `data\stock_system.xlsx` and follow **START HERE** in the **Settings** sheet:
   * **Settings**: shop name, and `System_Start_Date` (the day you start).
   * **Suppliers**: your suppliers. `Opening_Balance` = what you owe them **today**.
   * **Product_Master**: every product with `Opening_Stock` and `Opening_Cost` (the stock you have today).
   * **Customers**: customers who buy on credit. `Opening_Balance` = what they owe you **today**.
3. **Every day**, add rows under the last row of **Purchases**, **Sales**, **Customer_Payments**,
   **Supplier_Payments**. Use the dropdowns. Use `WALKIN` for ordinary cash customers.
4. **Save and close Excel**, then double-click **`run.bat`**. The workbook opens again with fresh results.
5. Look at the **Errors** sheet. Fix any listed row and run again.

### The sheets

| Sheet | You type | Python fills |
|---|---|---|
| Product_Master | everything | - |
| Purchases | IDs, date, supplier, product, quantity, unit cost, amount paid, invoice | Total_Cost, names |
| Sales | IDs, date, customer, product, quantity, unit price, amount paid, payment type | Total_Amount, names |
| Customers / Suppliers | name, phone, address, PAN, credit limit, **Opening_Balance** | Total, Paid, Balance (gray) |
| Customer_Payments / Supplier_Payments | ID, date, party, amount, method | - |
| Settings | shop name, start date, options | - |
| Stock_Summary, Dashboard, Errors | nothing | everything (rebuilt on every run) |

### What the program checks

Duplicate IDs; unknown products, customers or suppliers; zero or negative quantities; impossible,
missing or future dates; amount paid larger than the total; sales larger than the stock **on that
date** (purchases count first on the same day). A **credit-limit** breach is a warning, not an error.

### How the numbers are calculated

* **Average cost**: moving weighted average. Each sale is costed at the average cost on its own date.
* **Estimated gross profit** = sales - cost of goods sold. It does not include rent, salary, transport
  or discounts given later, so it is an *estimate*.
* **Credit**: payments settle the **oldest** unpaid bill first. The opening balance is the oldest bill.
  A bill older than 30 days (`CREDIT_DAYS` in `src/config.py`) is marked OVERDUE.
* All prices and profits are **excluding VAT**.
* The "as at" date for ageing is the latest transaction in the data.

---

## Commands

| Command | What it does |
|---|---|
| `run.bat` | Runs everything and opens the workbook (double-click) |
| `python main.py` | Runs everything |
| `python main.py --date 2026-12-10` | Reports for another day |
| `python main.py --file data\my_shop.xlsx` | Uses another workbook |
| `python main.py --open` | Opens the workbook in Excel afterwards |
| `python -m src.sample_data --force` | Sample shop |
| `python -m src.sample_data --errors --force` | Sample shop with deliberate mistakes |
| `python -m src.sample_data --blank --force` | Empty template for a real shop |
| `python run_tests.py` | Runs every test in a safe temporary folder |

## Troubleshooting

| Message | Fix |
|---|---|
| `Could not write results: close ... in Excel` | Close the workbook in Excel, run again |
| `Run stopped: Missing sheet(s) / column(s)` | A tab or header was renamed. Rename it back exactly |
| `venv\Scripts\python.exe not found` (run.bat) | Do "First-time setup" |
| `ModuleNotFoundError` | Activate the venv, then `pip install -r requirements.txt` |
| A row is missing from the reports | It is on the **Errors** sheet. Fix it and run again |
| Anything else | Read `logs\app.log` |

## Limits and ideas for the future

* Formulas and dropdowns are pre-filled down to **row 2000** of each sheet. Python reads **all** rows
  (20,000 sales take about 10 seconds), but rows past 2000 have no helper formulas.
* **Year-end rollover is manual**: copy the workbook, set each product's `Opening_Stock` / `Opening_Cost`
  from `Current_Stock` / `Avg_Cost` in Stock_Summary, set each `Opening_Balance` from the balance columns,
  clear the transaction sheets and set a new `System_Start_Date`.
* `VAT_Rate` is stored in Settings but **not used yet** (no VAT report).
* Dates are AD (`2026-12-01`). Bikram Sambat dates are not supported yet.
* One person at a time (it is an Excel file). No barcode scanner, no mobile app.
* Ideas: VAT report, Bikram Sambat dates, an automatic year-end rollover, a Streamlit web page, SQLite.

## Tests

`python run_tests.py` runs all 7 test files (phases 3 to 9) in an isolated temporary folder and never touches your real data.
Each phase has its own file (`tests/test_phase3.py` ... `tests/test_phase9.py`), with hand-calculated
examples that can be checked on paper.

## Phases

1 Architecture - 2 Setup - 3 Sample data - 4 Loader and validator - 5 Stock, cost and profit -
6 Sales reports - 7 Credit and payables - 8 Charts and dashboard - 9 Polish, opening balances,
blank template, launcher, tests, documents.
''',
    "DEMO_SCRIPT.md": r'''# Demo script: Smart Stock Management System (10 minutes)

Audience: a hardware shop owner, wholesaler or distributor. Goal: they see their own problems solved
(stock mistakes, forgotten credit, no idea of profit) and understand what daily use looks like.

## Before the demo (10 minutes, the day before)

```powershell
python -m src.sample_data --force
python -m src.sample_data --errors --force
python main.py
```

* Close Excel. Charge the laptop. Make the Excel window and fonts large.
* Open these in advance (tabs ready): `data\stock_system.xlsx` (Sales, Dashboard),
  the `reports` folder, `data\planted_errors.txt`.
* Know your numbers: sample shop = 20 products, about 245 sales in 3 months.
* Sample names, prices and phone numbers are **fictional**. Say so.

## The 10 minutes

**0:00 - The problem (1 min)**
Ask: "How do you know today how many bags of cement are left? Who owes you money and since when? What
did you earn this month?" Let them answer. Most say: "I check the shelf / my diary / I think so."

**1:00 - You only use Excel (2 min)**
Show the **Sales** sheet. Point out: blue headers = you type; gray = automatic. Click a Product_ID cell:
dropdown. Type a wrong quantity (-5): Excel refuses. Add one real sale on the next empty row, for example
`SAL-0245`, today's date, `WALKIN`, `P001`, quantity 2, price 960, paid 1920, `Cash`.
"Typing this takes 20 seconds. That is all the work."

**3:00 - One click (1 min)**
Save, close Excel, double-click **run.bat**. While it runs: "It first makes a backup, then checks every row."
The workbook opens again by itself.

**4:00 - The dashboard (2 min)**
Show **Dashboard**: sales today / this month, estimated gross profit, stock value.
Point at the red **LOW / OUT** card and the table: "These are the items to order today."
Show **Chase first**: customers with the oldest unpaid bill first, OVERDUE in yellow.
"Not a guess: the program counted every bill and every payment."

**6:00 - It catches mistakes (1.5 min)**
```powershell
python main.py --file data\stock_system_with_errors.xlsx
```
Open the red **Errors** sheet. Show: duplicate sale ID, selling 25 drills when 11 are in stock, an
unknown customer, an impossible date. "Each mistake has its exact Excel row. Nothing is deleted. The
wrong rows are simply kept out of the numbers until you fix them."

**7:30 - Reports and credit (1.5 min)**
Open `reports\weekly_...xlsx` (Summary and Daily_Trend) and `credit_report_...xlsx` (Receivables: name,
phone, amount, how old). "Print this on Sunday morning and call the first five."

**9:00 - Safety and next step (1 min)**
Show the `backups` folder: "A copy before every run." Say what a first week looks like: we enter your
products, your stock and what customers owe you today (Opening_Balance), then you start typing sales.

## Five-minute version
Sales sheet (1) -> run.bat (1) -> Dashboard (2) -> Errors sheet (1).

## Questions owners ask (honest answers)

| Question | Answer |
|---|---|
| Is the profit exact? | It is an **estimate**: sales minus the average purchase cost, excluding VAT. Rent, salary and transport are not included. |
| What about VAT? | Prices are entered excluding VAT. A VAT report is **not built yet**. |
| Can I use Nepali (BS) dates? | Not yet. Dates are `2026-12-01`. It can be added. |
| Can two people enter data? | One person at a time (it is one Excel file). Others can type on another copy that is merged later. |
| I already have credit (udhaar) on my books. | Type it as `Opening_Balance` for each customer and supplier on the start day. |
| Is my data safe? | A backup is made before every run; wrong rows are never deleted; nothing leaves your computer. |
| What if Excel is open? | The program says "close it in Excel and run again" and changes nothing. |
| How many rows can it handle? | Tested with 20,000 sales: about 10 seconds. |
| Do I need internet? | No. |
| What if I make a typing mistake? | Excel dropdowns prevent most. The rest appear on the Errors sheet with the row number. |

## After the demo
Write down what they asked for that is not built (their words). That list is your next version.
''',
    "requirements.txt": r'''# Smart Stock Management System - libraries
# Tested with: Python 3.12, pandas 3.0, openpyxl 3.1, matplotlib 3.11 (pillow comes with matplotlib)
pandas
openpyxl
matplotlib
pillow
''',
    ".gitignore": r'''# Python
venv/
__pycache__/
*.pyc

# Your shop's real data and everything the program creates (never put these on GitHub)
data/*.xlsx
data/planted_errors.txt
backups/
logs/
reports/

# Excel temporary files
~$*.xlsx
''',
    "tests/test_phase9.py": r'''"""Phase 9 checks: opening balances, blank template for a real shop, launcher, backups, test runner, scale.

Run from the project root (venv active), AFTER building both workbooks:
    python -m src.sample_data --force
    python -m src.sample_data --errors --force
    python tests/test_phase9.py
(or simply run everything:  python run_tests.py)
Your real workbooks, backups and reports are never touched: everything goes to a temp folder.
"""
import contextlib
import datetime as dt
import io
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import pandas as pd
from openpyxl import load_workbook

import run_tests
from src import backup, balances, calculator, config, loader, sample_data, validator

S = config.SHEETS
TMP = Path(tempfile.mkdtemp(prefix="stock_test9_"))
TODAY = pd.Timestamp("2026-12-20")
T = pd.Timestamp
results = {"pass": 0, "fail": 0}


def check(name, condition):
    results["pass" if condition else "fail"] += 1
    print(f"  [{'PASS' if condition else 'FAIL'}] {name}")


def close(a, b, tol=0.01):
    return abs(a - b) <= tol


def isolate():
    """Send backups and reports of main.py to the temp folder."""
    config.BACKUP_DIR = TMP / "backups"
    config.REPORT_DIR = TMP / "reports"


def run_main(*args) -> tuple:
    import main as app
    sys.argv = ["main.py", *map(str, args)]
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = app.main()
    return code, out.getvalue()


def make_shop(path: Path, extra=None, keep_backups=30) -> None:
    """A real shop's first week, typed into the BLANK template (this is what an owner does)."""
    wb = sample_data.build_workbook(sample_data.blank_data(), blank=True)
    wb[S["settings"]]["B2"] = "Test Shop"
    wb[S["settings"]]["B6"] = keep_backups
    wb[S["settings"]]["B8"] = dt.datetime(2026, 11, 1)               # System_Start_Date

    def put(sheet, row, values):
        for col, value in values.items():
            wb[sheet][f"{col}{row}"] = value

    put(S["suppliers"], 2, dict(A="SUP001", B="Everest Cement", C="9841000001", D="Birgunj", I=5000))
    put(S["products"], 2, dict(A="P001", B="Ambe Cement 50kg", C="Cement", D="Ambe", E="Bag", F=100, G=880,
                               H=960, I=40, J="SUP001", K="Active"))
    put(S["customers"], 3, dict(A="CUS001", B="Ram Builders", C="9851000001", D="Ward 3", F=100000, J=20000))
    put(S["purchases"], 2, dict(A="PUR-0001", B=dt.datetime(2026, 11, 2), C="SUP001", D="P001", E=50, F=900,
                                H=20000, I="INV-1"))
    put(S["sales"], 2, dict(A="SAL-0001", B=dt.datetime(2026, 11, 3), C="CUS001", D="P001", E=10, F=960, H=0, I="Credit"))
    put(S["sales"], 3, dict(A="SAL-0002", B=dt.datetime(2026, 11, 3), C="WALKIN", D="P001", E=5, F=960, H=4800, I="Cash"))
    put(S["customer_payments"], 2, dict(A="CPAY-0001", B=dt.datetime(2026, 11, 5), C="CUS001", D=15000, E="Cash"))
    put(S["supplier_payments"], 2, dict(A="SPAY-0001", B=dt.datetime(2026, 11, 6), C="SUP001", D=10000, E="Bank"))
    if extra:
        extra(wb)
    wb.save(path)


# --------------------------------------------------------------------------------------
def test_opening_balances_math():
    print("\n== 1. Opening balances (hand-calculated) ==")
    cust = pd.DataFrame([dict(Customer_ID="C1", Customer_Name="Ram", Phone="9800000001", Credit_Limit=1100, Opening_Balance=1000),
                         dict(Customer_ID="C2", Customer_Name="Sita", Phone="9800000002", Credit_Limit=500, Opening_Balance=0)])
    sup = pd.DataFrame([dict(Supplier_ID="S1", Supplier_Name="Supplier", Phone="9810000000", Opening_Balance=800)])
    sal = pd.DataFrame([dict(Excel_Row=2, Sale_ID="S01", Date=T("2026-10-01"), Customer_ID="C1", Quantity=1, Unit_Price=500, Amount_Paid=0)])
    pur = pd.DataFrame([dict(Excel_Row=2, Purchase_ID="PU1", Date=T("2026-10-05"), Supplier_ID="S1", Quantity=1, Unit_Cost=1000, Amount_Paid=400)])
    cp = pd.DataFrame([dict(Excel_Row=2, Payment_ID="CP1", Date=T("2026-10-20"), Customer_ID="C1", Amount=300)])
    sp = pd.DataFrame([dict(Excel_Row=2, Payment_ID="SP1", Date=T("2026-10-10"), Supplier_ID="S1", Amount=200)])
    clean = {"customers": cust, "suppliers": sup, "sales": sal, "purchases": pur,
             "customer_payments": cp, "supplier_payments": sp}
    res = balances.calculate_balances(clean, opening_date=T("2026-09-15"))

    c1 = res.customers.set_index("Customer_ID").loc["C1"]
    check("C1: owed 1,000 at the start + bought 500 - paid 300 = owes 1,200",
          close(c1.Opening_Balance, 1000) and close(c1.Total_Sales, 500) and close(c1.Total_Paid, 300) and close(c1.Balance_Due, 1200))
    bills = res.customer_bills.query("Party_ID == 'C1'").set_index("Bill_ID")
    check("The 300 payment settles the OPENING balance first (700 left), the new sale is untouched (500)",
          close(bills.at["OPENING", "Remaining"], 700) and close(bills.at["S01", "Remaining"], 500))
    check("The opening bill is dated on the start day and is the oldest (35 days at the last transaction)",
          bills.at["OPENING", "Date"] == T("2026-09-15") and c1.Oldest_Unpaid_Date == T("2026-09-15") and c1.Days_Outstanding == 35)
    check("Opening balance counts in the credit limit: 1,200 > 1,100 -> OVER LIMIT + OVERDUE", c1.Status == "OVER LIMIT + OVERDUE")
    check("Ageing: opening 700 is 31-60 days old, the new sale 500 is 0-30", close(c1.Age_31_60, 700) and close(c1.Age_0_30, 500))
    check("Totals: receivable 1,200; overdue (older than 30 days) 700", close(res.kpis["total_receivable"], 1200) and close(res.kpis["receivable_overdue"], 700))
    check("A customer with no opening balance has no OPENING bill", res.customer_bills.query("Party_ID == 'C2'").empty)

    s1 = res.suppliers.set_index("Supplier_ID").loc["S1"]
    check("S1: owed 800 at the start + bought 1,000 - paid 400 - paid 200 = owes 1,200",
          close(s1.Opening_Balance, 800) and close(s1.Total_Purchased, 1000) and close(s1.Total_Paid, 600) and close(s1.Balance_Payable, 1200))
    sb = res.supplier_bills.query("Party_ID == 'S1'").set_index("Bill_ID")
    check("Supplier payment settles the opening balance first (800 - 200 = 600 left)", close(sb.at["OPENING", "Remaining"], 600) and close(sb.at["PU1", "Remaining"], 600))
    check("Balance = sum of open bills (customers and suppliers)",
          close(res.customer_bills.Remaining.sum(), res.kpis["total_receivable"]) and close(res.supplier_bills.Remaining.sum(), res.kpis["total_payable"]))

    default_date = balances.calculate_balances(clean)
    check("Without a start date the opening bill is dated the day before the first transaction (30 Sep)",
          default_date.customer_bills.query("Bill_ID == 'OPENING'").Date.iloc[0] == T("2026-09-30"))

    old_style = {k: v.drop(columns=["Opening_Balance"], errors="ignore") for k, v in clean.items()}
    res_old = balances.calculate_balances(old_style)
    check("Old workbooks without an Opening_Balance column still work (balance = sales - payments)",
          close(res_old.customers.set_index("Customer_ID").at["C1", "Balance_Due"], 200))


def test_validation_of_opening_balance():
    print("\n== 2. Opening balance validation ==")
    path = TMP / "opening_validation.xlsx"

    def extra(wb):
        ws = wb[S["customers"]]
        for row, (cid, limit, opening) in enumerate([("CUS002", 1000, -5), ("CUS003", 1000, "abc"), ("CUS004", 1000, None),
                                                     ("CUS005", 1000, "1,500"), ("CUS006", 1000, 900), ("CUS007", 1000, 0)], start=4):
            ws[f"A{row}"], ws[f"B{row}"], ws[f"F{row}"] = cid, f"Customer {cid}", limit
            if opening is not None:
                ws[f"J{row}"] = opening
        sales = wb[S["sales"]]
        for r, (sid, cid) in enumerate([("SAL-0003", "CUS006"), ("SAL-0004", "CUS007")], start=4):
            for col, v in zip("ABCDEFHI", (sid, dt.datetime(2026, 11, 4), cid, "P001", 1, 960, 0, "Credit")):
                sales[f"{col}{r}"] = v

    make_shop(path, extra)
    res = validator.validate_all(loader.load_all(path), today=TODAY)
    issues = res.issues
    rules = lambda rid: set(issues[issues.Record_ID == rid].Rule)
    check("Negative opening balance is rejected", "INVALID_AMOUNT" in rules("CUS002"))
    check("Text in Opening_Balance is rejected", "INVALID_AMOUNT" in rules("CUS003"))
    clean_c = res.clean["customers"].set_index("Customer_ID")
    check("Blank opening balance = 0 and is accepted", "CUS004" in clean_c.index and clean_c.at["CUS004", "Opening_Balance"] == 0)
    check("'1,500' typed with a comma is read as 1,500", close(clean_c.at["CUS005", "Opening_Balance"], 1500))
    check("A credit sale that pushes opening 900 + 960 over the 1,000 limit gives a WARNING", "CREDIT_LIMIT" in rules("SAL-0003"))
    check("The same sale to a customer with no opening balance does not", "CREDIT_LIMIT" not in rules("SAL-0004"))
    check("Rejected customers are not usable (rows 4 and 5 are excluded)", "CUS002" not in clean_c.index and "CUS003" not in clean_c.index)


def test_first_week_of_a_real_shop():
    print("\n== 3. A real shop's first week, typed into the blank template ==")
    isolate()
    path = TMP / "shop.xlsx"
    make_shop(path)
    code, text = run_main("--file", path)
    check("main.py runs on a hand-typed workbook (exit 0)", code == 0)

    wb = load_workbook(path)
    st = wb[S["stock"]]
    check("Stock: 100 + 50 bought - 15 sold = 135 bags", st["A2"].value == "P001" and close(st["H2"].value, 135))
    check("Weighted-average cost: (88,000 + 45,000) / 150 = 886.67, stock value 119,700", close(st["I2"].value, 886.67) and close(st["J2"].value, 119700, 0.5))
    check("Total stock value row is a formula (there is a product now)", st["J3"].value == "=SUM(J2:J2)")

    cu = wb[S["customers"]]
    check("Customers: Ram Builders sold 9,600, paid 15,000, owes 14,600 (opening 20,000 included)",
          close(cu["G3"].value, 9600) and close(cu["H3"].value, 15000) and close(cu["I3"].value, 14600))
    check("Customers: the Opening_Balance the owner typed is untouched (20,000)", cu["J3"].value == 20000)
    su = wb[S["suppliers"]]
    check("Suppliers: bought 45,000, paid 30,000, owes 20,000 (opening 5,000 included)",
          close(su["F2"].value, 45000) and close(su["G2"].value, 30000) and close(su["H2"].value, 20000))
    check("Suppliers: Opening_Balance untouched (5,000)", su["I2"].value == 5000)

    res = validator.validate_all(loader.load_all(path), today=TODAY)
    calc = calculator.calculate(res.clean)
    bal = balances.calculate_balances(res.clean, opening_date=res.settings["System_Start_Date"])
    check("No errors and no warnings in the hand-typed workbook", res.error_count == 0 and res.warning_count == 0)
    check("Sales 14,400, cost 13,300, estimated gross profit 1,100", close(calc.kpis["total_sales"], 14400) and close(calc.kpis["total_cogs"], 13300, 0.5) and close(calc.kpis["gross_profit"], 1100, 0.5))
    bills = bal.customer_bills.set_index("Bill_ID")
    check("Customer bills: opening 5,000 left after the 15,000 payment + sale of 9,600 untouched",
          close(bills.at["OPENING", "Remaining"], 5000) and close(bills.at["SAL-0001", "Remaining"], 9600))
    check("Supplier bills: opening fully paid, 20,000 of the purchase still open",
          "OPENING" not in set(bal.supplier_bills.Bill_ID) and close(bal.supplier_bills.set_index("Bill_ID").at["PUR-0001", "Remaining"], 20000))
    check("Dashboard sheet and reports were created", len(wb[S["dashboard"]]._images) == 6 and any(config.REPORT_DIR.glob("credit_report_*.xlsx")))
    check("Console shows what customers owe", "14,600.00" in text)


def test_blank_template():
    print("\n== 4. Blank template ==")
    path = TMP / "blank.xlsx"
    with mock.patch.object(sys, "argv", ["sample_data", "--blank", "--output", str(path)]):
        sample_data.main()
    wb = load_workbook(path)
    sample = load_workbook(config.WORKBOOK_PATH)
    check("Same 10 sheets, same order as the sample workbook", wb.sheetnames == sample.sheetnames[:10] == list(S.values()) or wb.sheetnames == sample.sheetnames[:len(wb.sheetnames)])
    same_headers = all([c.value for c in wb[name][1]] == [c.value for c in sample[name][1]] for name in wb.sheetnames
                       if name not in (S["dashboard"], config.ERRORS_SHEET))
    check("Identical column headers on every sheet", same_headers)
    counts = {name: sum(1 for r in wb[name].iter_rows(min_row=2, max_col=1) if r[0].value not in (None, ""))
              for name in (S["products"], S["suppliers"], S["purchases"], S["sales"], S["customer_payments"], S["supplier_payments"])}
    check("No products, suppliers or transactions in the blank template", all(v == 0 for v in counts.values()))
    check("Customers has only the WALKIN row", [wb[S["customers"]][f"A{r}"].value for r in (2, 3)] == ["WALKIN", None])
    settings = {wb[S["settings"]].cell(r, 1).value: wb[S["settings"]].cell(r, 2).value for r in range(2, 10)}
    check("Settings: placeholder shop name and a start date", settings["Shop_Name"] == "My Hardware Shop" and isinstance(settings["System_Start_Date"], dt.datetime))
    legend = " ".join(str(wb[S["settings"]].cell(r, 5).value) for r in range(1, 14))
    check("Settings sheet explains the start-up steps and does not say 'FICTIONAL'", "START HERE" in legend and "FICTIONAL" not in legend)
    check("Opening_Balance is a blue (input) column on Customers and Suppliers",
          wb[S["customers"]]["J1"].value == "Opening_Balance" and wb[S["customers"]]["J1"].fill.fgColor.rgb[-6:] == "1F4E78"
          and wb[S["suppliers"]]["I1"].value == "Opening_Balance" and wb[S["suppliers"]]["I1"].fill.fgColor.rgb[-6:] == "1F4E78")
    check("Dates typed into new rows are formatted yyyy-mm-dd (Sales!B2000)", wb[S["sales"]]["B2000"].number_format == "yyyy-mm-dd")
    check("Formulas and dropdowns are in place (Sales!G2, 6+ dropdowns)",
          str(wb[S["sales"]]["G2"].value).startswith("=") and len(wb[S["sales"]].data_validations.dataValidation) >= 6)
    check("The sample workbook also has the Opening_Balance column (left empty)",
          sample[S["customers"]]["J1"].value == "Opening_Balance" and sample[S["customers"]]["J2"].value is None)

    isolate()
    code, text = run_main("--file", path)
    out = load_workbook(path)
    check("main.py runs on the blank template without crashing (exit 0)", code == 0)
    check("Stock_Summary says 'No products yet' and has no self-referencing formula",
          str(out[S["stock"]]["A2"].value).startswith("No products yet") and out[S["stock"]]["J2"].value is None)
    check("Errors sheet says OK, the Dashboard still has its 6 charts", out[config.ERRORS_SHEET]["A2"].value == "OK" and len(out[S["dashboard"]]._images) == 6)

    # the CLI protects existing files
    wb2 = load_workbook(path)
    wb2.create_sheet("Marker")
    wb2.save(path)
    with mock.patch.object(sys, "argv", ["sample_data", "--blank", "--output", str(path)]):
        sample_data.main()
    check("--blank refuses to overwrite an existing workbook (your data is safe)", "Marker" in load_workbook(path).sheetnames)
    with mock.patch.object(sys, "argv", ["sample_data", "--blank", "--force", "--output", str(path)]):
        sample_data.main()
    check("--blank --force does overwrite", "Marker" not in load_workbook(path).sheetnames)
    with mock.patch.object(sys, "argv", ["sample_data", "--blank", "--errors"]), contextlib.redirect_stderr(io.StringIO()):
        try:
            sample_data.main()
            rejected = False
        except SystemExit as exc:
            rejected = exc.code == 2
    check("--blank together with --errors is rejected", rejected)


def test_old_workbooks_still_work():
    print("\n== 5. Workbooks made before Phase 9 ==")
    path = TMP / "old_style.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, path)
    wb = load_workbook(path)
    wb[S["customers"]].delete_cols(10)
    wb[S["suppliers"]].delete_cols(9)
    wb.save(path)
    data = loader.load_all(path)
    res = validator.validate_all(data, today=TODAY)
    check("A workbook without the Opening_Balance columns loads and validates with no issues", res.error_count == 0 and res.warning_count == 0)
    reference = balances.calculate_balances(validator.validate_all(loader.load_all(config.WORKBOOK_PATH), today=TODAY).clean)
    old = balances.calculate_balances(res.clean)
    check("... and gives exactly the same balances", all(close(a, b) for a, b in zip(old.customers.Balance_Due, reference.customers.Balance_Due)))


def test_launcher_options():
    print("\n== 6. --open, backups, folders ==")
    isolate()
    path = TMP / "launch.xlsx"
    make_shop(path)
    with mock.patch.object(os, "startfile", create=True) as opener:
        code, _ = run_main("--file", path, "--open")
    check("--open opens the finished workbook in Excel", code == 0 and opener.call_count == 1 and Path(opener.call_args[0][0]) == path.resolve())
    with mock.patch.object(os, "startfile", create=True) as opener:
        run_main("--file", path)
    check("Without --open nothing is opened", opener.call_count == 0)
    with mock.patch.object(os, "startfile", create=True) as opener:
        code, _ = run_main("--file", TMP / "missing.xlsx", "--open")
    check("A failed run never opens Excel", code == 1 and opener.call_count == 0)
    with mock.patch.object(os, "startfile", create=True, side_effect=OSError("no Excel")):
        code, _ = run_main("--file", path, "--open")
    check("If Excel cannot be opened the run still finishes (exit 0)", code == 0)

    keep_path = TMP / "keepshop.xlsx"
    make_shop(keep_path, keep_backups=2)
    config.BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    for n in range(1, 4):
        (config.BACKUP_DIR / f"keepshop_2026010{n}_000000.xlsx").write_bytes(b"old")
    run_main("--file", keep_path)
    left = sorted(p.name for p in config.BACKUP_DIR.glob("keepshop_*.xlsx"))
    check("Backup_Keep_Count = 2 in Settings is obeyed (3 old + 1 new -> 2 left, the newest ones)",
          len(left) == 2 and "keepshop_20260101_000000.xlsx" not in left and "keepshop_20260102_000000.xlsx" not in left)
    other = config.BACKUP_DIR / "keepshop_with_errors_20260101_000000.xlsx"
    other.write_bytes(b"x")
    backup.prune_old_backups(keep_path, keep=1)
    check("Pruning never deletes backups of a differently named workbook", other.exists())

    home = TMP / "home"
    env = {k: v for k, v in os.environ.items() if k != "STOCK_SYSTEM_HOME"}
    plain = subprocess.run([sys.executable, "-c", "from src import config; print(config.DATA_DIR)"], cwd=ROOT, env=env, capture_output=True, text=True).stdout.strip()
    moved = subprocess.run([sys.executable, "-c", "from src import config; print(config.DATA_DIR)"], cwd=ROOT,
                           env=dict(env, STOCK_SYSTEM_HOME=str(home)), capture_output=True, text=True).stdout.strip()
    check("STOCK_SYSTEM_HOME moves every data folder (used by run_tests.py); normally it is the project's data folder",
          Path(plain) == ROOT / "data" and Path(moved) == home / "data")


def test_project_files():
    print("\n== 7. Launcher, test runner and documents ==")
    bat = (ROOT / "run.bat").read_text(encoding="utf-8")
    check("run.bat uses the project's own Python and passes --open and any extra options",
          "venv\\Scripts\\python.exe" in bat and "main.py --open %*" in bat and "pause" in bat.lower())
    check("run.bat explains itself when the environment is missing", "First-time setup" in bat)
    check("run_tests.py reads the result line", run_tests.parse_result("x\nRESULT: 63 passed, 1 failed\n") == (63, 1)
          and run_tests.parse_result("nothing here") is None and run_tests.parse_result("RESULT: 1 passed, 0 failed\nRESULT: 7 passed, 2 failed") == (7, 2))
    req = (ROOT / "requirements.txt").read_text().lower()
    check("requirements.txt lists pandas, openpyxl, matplotlib, pillow", all(n in req for n in ("pandas", "openpyxl", "matplotlib", "pillow")))
    git = (ROOT / ".gitignore").read_text()
    check(".gitignore keeps real data, backups, logs, reports and venv out of GitHub", all(n in git for n in ("venv/", "data/*.xlsx", "backups/", "logs/", "reports/")))
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    check("README explains setup, the daily routine, the blank template and the tests",
          all(n in readme for n in ("First-time setup", "run.bat", "--blank", "run_tests.py", "Opening_Balance")))
    demo = (ROOT / "DEMO_SCRIPT.md").read_text(encoding="utf-8")
    check("DEMO_SCRIPT.md exists and covers the planted-errors demo", "with_errors" in demo and "Dashboard" in demo)


def test_scale():
    print("\n== 8. Many rows ==")
    isolate()
    path = TMP / "scale.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, path)
    wb = load_workbook(path)
    st = wb[S["settings"]]
    for r in range(2, 12):
        if st.cell(r, 1).value == "Allow_Negative_Stock":
            st.cell(r, 2).value = "Yes"
    ws = wb[S["sales"]]
    row = 2
    while ws.cell(row, 1).value:
        row += 1
    base = loader.load_all(config.WORKBOOK_PATH)
    before = float((base["sales"].Quantity * base["sales"].Unit_Price).sum())
    extra_rows = 3000
    for i in range(extra_rows):
        r = row + i
        for col, v in zip("ABCDEFHI", (f"SAL-9{i:05d}", dt.datetime(2026, 9, 15) + dt.timedelta(days=i % 80), "WALKIN",
                                       f"P{i % 20 + 1:03d}", 1, 500, 500, "Cash")):
            ws[f"{col}{r}"] = v
    wb.save(path)
    started = time.time()
    code, text = run_main("--file", path)
    seconds = time.time() - started
    res = validator.validate_all(loader.load_all(path), today=TODAY)
    total = float((res.clean["sales"].Quantity * res.clean["sales"].Unit_Price).sum())
    check(f"{extra_rows:,} extra sales rows are processed correctly (total sales {total:,.0f})", code == 0 and close(total, before + extra_rows * 500, 1))
    check(f"... in a sensible time ({seconds:.0f} s; the limit here is 180 s)", seconds < 180)


if __name__ == "__main__":
    try:
        test_opening_balances_math()
        test_validation_of_opening_balance()
        test_first_week_of_a_real_shop()
        test_blank_template()
        test_old_workbooks_still_work()
        test_launcher_options()
        test_project_files()
        test_scale()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print(f"\nRESULT: {results['pass']} passed, {results['fail']} failed")
    sys.exit(1 if results["fail"] else 0)
''',
}


# ----------------------------------------------------------------------------------------------
# THE ENGINE (read this part if you want to see how the upgrade works)
# ----------------------------------------------------------------------------------------------
def apply_patch(content: str, patch: tuple):
    """Returns (new_content, status). status = 'applied', 'already' or an error text."""
    kind = patch[0]
    if kind == "replace":
        _, old, new = patch
        if new in content:
            return content, "already"
        found = content.count(old)
        if found == 1:
            return content.replace(old, new, 1), "applied"
        return content, "not found in your file" if found == 0 else f"found {found} times (expected once)"
    _, start, end, new = patch
    if new in content:
        return content, "already"
    s = content.find(start)
    if s < 0:
        return content, "start marker not found in your file"
    e = content.find(end, s + len(start))
    if e < 0:
        return content, "end marker not found in your file"
    return content[:s] + new + content[e:], "applied"


def main() -> int:
    root = Path.cwd()
    if not (root / "src").is_dir() or not (root / "main.py").exists():
        print("Run this from the stock_system folder (the one that contains main.py and src).")
        return 1

    staged, problems, report = {}, [], []
    for rel, patches in PATCHES.items():
        path = root / rel
        if not path.exists():
            problems.append(f"{rel}: file not found")
            continue
        original = path.read_text(encoding="utf-8")
        content = original
        for number, patch in enumerate(patches, start=1):
            content, status = apply_patch(content, patch)
            report.append((rel, number, status))
            if status not in ("applied", "already"):
                problems.append(f"{rel}: edit {number} - {status}")
        if content != original:
            staged[rel] = (original, content)

    new_files = {}
    for rel, content in NEW_FILES.items():
        path = root / rel
        before = path.read_text(encoding="utf-8") if path.exists() else None
        if before != content:
            new_files[rel] = (before, content)

    if problems:
        print("STOPPED - nothing was changed. These edits do not fit your files:")
        for line in problems:
            print("   *", line)
        print("\nSend me these lines (and the file named) and I will give you a fix.")
        return 1

    saved = root / "backups" / "phase9_before"
    for rel, (original, content) in {**staged, **{k: v for k, v in new_files.items() if v[0] is not None}}.items():
        target = saved / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(original, encoding="utf-8")
    for rel, (_, content) in {**staged, **new_files}.items():
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content, encoding="utf-8")

    applied = sum(1 for _, _, s in report if s == "applied")
    print(f"Edited {len(staged)} existing file(s): {applied} edit(s) applied, "
          f"{len(report) - applied} were already in place.")
    for rel in staged:
        print("   edited :", rel)
    for rel, (before, _) in new_files.items():
        print("   " + ("replaced:" if before is not None else "created :"), rel)
    if not staged and not new_files:
        print("Everything was already up to date.")
    else:
        print("\nOld copies of changed files are in backups\\phase9_before\\")
    print("\nNext:  python run_tests.py")
    return 0


if __name__ == "__main__":
    sys.exit(main())