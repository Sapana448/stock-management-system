"""Phase 9 checks: opening balances, blank template for a real shop, launcher, backups, test runner, scale.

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
