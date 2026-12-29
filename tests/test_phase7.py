"""Phase 7 checks: customer credit, supplier payables, ageing, credit report, Customers/Suppliers sheets.

Run from the project root (venv active), AFTER building both workbooks:
    python -m src.sample_data --force
    python -m src.sample_data --errors --force
    python tests/test_phase7.py
Your real workbooks and your reports folder are never touched: everything goes to a temp folder.
"""
import contextlib
import io
import shutil
import sys
import tempfile
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd
from openpyxl import load_workbook

from src import balances, calculator, config, excel_writer, loader, sample_data, validator
from src.sample_data import ERRORS_WORKBOOK_PATH

S = config.SHEETS
TODAY = pd.Timestamp("2026-12-20")
TMP = Path(tempfile.mkdtemp(prefix="stock_test7_"))
results = {"pass": 0, "fail": 0}
T = pd.Timestamp


def check(name, condition):
    results["pass" if condition else "fail"] += 1
    print(f"  [{'PASS' if condition else 'FAIL'}] {name}")


def close(a, b, tol=0.01):
    return abs(a - b) <= tol


def build(customers, sales=(), cpay=(), suppliers=(("S1", "Supplier One"), ("S2", "Supplier Two")),
          purchases=(), spay=()):
    """Tiny clean-data dictionary. Every sale / purchase has quantity 1, so price = total.
    customers: (id, name, limit)   sales: (date, customer, total, paid)   cpay: (date, customer, amount)
    purchases: (date, supplier, total, paid)   spay: (date, supplier, amount)"""
    cust = pd.DataFrame([dict(Customer_ID=i, Customer_Name=n, Phone="9800000000", Credit_Limit=lim)
                         for i, n, lim in customers])
    sup = pd.DataFrame([dict(Supplier_ID=i, Supplier_Name=n, Phone="9810000000") for i, n in suppliers])
    sal = pd.DataFrame([dict(Excel_Row=i + 2, Sale_ID=f"S{i + 1:02d}", Date=T(d), Customer_ID=c, Quantity=1,
                             Unit_Price=t, Amount_Paid=p) for i, (d, c, t, p) in enumerate(sales)],
                       columns=["Excel_Row", "Sale_ID", "Date", "Customer_ID", "Quantity", "Unit_Price", "Amount_Paid"])
    pur = pd.DataFrame([dict(Excel_Row=i + 2, Purchase_ID=f"PU{i + 1:02d}", Date=T(d), Supplier_ID=s, Quantity=1,
                             Unit_Cost=t, Amount_Paid=p) for i, (d, s, t, p) in enumerate(purchases)],
                       columns=["Excel_Row", "Purchase_ID", "Date", "Supplier_ID", "Quantity", "Unit_Cost", "Amount_Paid"])
    cp = pd.DataFrame([dict(Excel_Row=i + 2, Payment_ID=f"CP{i + 1}", Date=T(d), Customer_ID=c, Amount=a)
                       for i, (d, c, a) in enumerate(cpay)],
                      columns=["Excel_Row", "Payment_ID", "Date", "Customer_ID", "Amount"])
    sp = pd.DataFrame([dict(Excel_Row=i + 2, Payment_ID=f"SP{i + 1}", Date=T(d), Supplier_ID=s, Amount=a)
                       for i, (d, s, a) in enumerate(spay)],
                      columns=["Excel_Row", "Payment_ID", "Date", "Supplier_ID", "Amount"])
    return {"customers": cust, "suppliers": sup, "sales": sal, "purchases": pur,
            "customer_payments": cp, "supplier_payments": sp}


def c_row(res, cid):
    return res.customers.set_index("Customer_ID").loc[cid]


# --------------------------------------------------------------------------------------
def test_hand_calculated():
    print("\n== 1. Hand-calculated customer credit (check on paper!) ==")
    clean = build(
        customers=[("WALKIN", "Walk-in", 0), ("C1", "Ram", 1000), ("C2", "Sita", 100), ("C3", "Gopal", 1000),
                   ("C4", "Hari", 1000), ("C5", "Mina", 1000)],
        sales=[("2026-10-01", "C1", 500, 0), ("2026-10-20", "C1", 300, 100), ("2026-11-25", "C1", 400, 400),
               ("2026-11-01", "C2", 250, 0), ("2026-11-20", "C3", 300, 0), ("2026-11-05", "C4", 100, 0),
               ("2026-11-15", "C5", 100.10, 0)],
        cpay=[("2026-10-25", "C1", 300), ("2026-11-30", "C1", 100), ("2026-11-10", "C3", 500),
              ("2026-11-05", "C4", 100), ("2026-11-15", "C5", 100.10)])
    res = balances.calculate_balances(clean)
    check("'As at' date = the latest transaction (30 Nov 2026)", res.as_of == T("2026-11-30"))

    c1 = c_row(res, "C1")
    check("C1: sold 1,200, paid 900 (100 + 400 at sale, 300 + 100 later), owes 300",
          close(c1.Total_Sales, 1200) and close(c1.Total_Paid, 900) and close(c1.Balance_Due, 300))
    check("C1: credit limit 1,000 so 700 still available", close(c1.Available_Credit, 700))
    check("C1: oldest unpaid bill is 1 Oct, 60 days old", c1.Oldest_Unpaid_Date == T("2026-10-01") and c1.Days_Outstanding == 60)
    bills = res.customer_bills.query("Party_ID == 'C1'").set_index("Bill_ID")
    check("C1: payments settle the OLDEST bill first (S01 has 100 left, S02 still 200)",
          close(bills.at["S01", "Remaining"], 100) and close(bills.at["S02", "Remaining"], 200))
    check("C1: both open bills are 31-60 days old (100 + 200)", close(c1.Age_31_60, 300) and c1.Age_0_30 == 0)
    check("C1: status OVERDUE (older than 30 days)", c1.Status == "OVERDUE")
    check("C1: last sale 25 Nov, last payment 30 Nov", c1.Last_Sale_Date == T("2026-11-25") and c1.Last_Payment_Date == T("2026-11-30"))

    c2 = c_row(res, "C2")
    check("C2: owes 250 but the limit is 100 -> OVER LIMIT (29 days old, not overdue)",
          close(c2.Balance_Due, 250) and c2.Status == "OVER LIMIT" and c2.Days_Outstanding == 29)
    check("C2: available credit is negative (-150)", close(c2.Available_Credit, -150))

    c3 = c_row(res, "C3")
    check("C3: paid 500 in advance, then bought 300 -> advance of 200 left, status Advance",
          close(c3.Balance_Due, -200) and c3.Status == "Advance" and pd.isna(c3.Days_Outstanding))
    check("C3: the advance paid the later bill (no open bill)", res.customer_bills.query("Party_ID == 'C3'").empty)

    check("C4: payment on the SAME day as the sale clears it", close(c_row(res, "C4").Balance_Due, 0) and c_row(res, "C4").Status == "Clear")
    check("C5: 100.10 sale and 100.10 payment leave no rounding dust", c_row(res, "C5").Status == "Clear")
    check("A customer who never bought anything shows zeros", c_row(res, "WALKIN").Total_Sales == 0 and c_row(res, "WALKIN").Status == "Clear")

    k = res.kpis
    check("Total receivable = 300 + 250 = 550 from 2 customers", close(k["total_receivable"], 550) and k["customers_owing"] == 2)
    check("Over limit count 1; customer advances 200", k["over_limit_count"] == 1 and close(k["customer_advances"], 200))
    check("Receivable older than 30 days = 300 (only C1's bills)", close(k["receivable_overdue"], 300))
    check("Open bills add up to the receivable total", close(res.customer_bills.Remaining.sum(), k["total_receivable"]))
    check("Customers' Balance_Due = Total_Sales - Total_Paid for every customer",
          all(close(r.Balance_Due, r.Total_Sales - r.Total_Paid) for r in res.customers.itertuples()))

    print("\n== 2. Hand-calculated supplier payables ==")
    clean = build(customers=[("WALKIN", "Walk-in", 0)],
                  purchases=[("2026-10-05", "S1", 1000, 400), ("2026-11-25", "S2", 500, 500)],
                  spay=[("2026-11-10", "S1", 200)],
                  sales=[("2026-11-30", "WALKIN", 10, 10)])
    res = balances.calculate_balances(clean)
    s1 = res.suppliers.set_index("Supplier_ID").loc["S1"]
    check("S1: bought 1,000, paid 400 at purchase + 200 later, owes 400",
          close(s1.Total_Purchased, 1000) and close(s1.Total_Paid, 600) and close(s1.Balance_Payable, 400))
    check("S1: oldest unpaid bill 5 Oct = 56 days old, 31-60 bucket, OVERDUE",
          s1.Days_Outstanding == 56 and close(s1.Age_31_60, 400) and s1.Status == "OVERDUE")
    check("S2: paid in full -> Clear", res.suppliers.set_index("Supplier_ID").loc["S2"].Status == "Clear")
    check("Payable total 400, overdue 400", close(res.kpis["total_payable"], 400) and close(res.kpis["payable_overdue"], 400))

    print("\n== 3. Edge cases ==")
    res = balances.calculate_balances(build(customers=[("WALKIN", "Walk-in", 0), ("C1", "Ram", 100)]))
    check("No transactions at all: no crash, everything zero",
          res.kpis["total_receivable"] == 0 and res.customer_bills.empty and res.supplier_bills.empty)
    check("Bucket boundaries: 30 -> 0-30, 31 -> 31-60, 90 -> 61-90, 91 -> 90+",
          [balances.bucket_for(d) for d in (30, 31, 60, 61, 90, 91)] ==
          ["Age_0_30", "Age_31_60", "Age_31_60", "Age_61_90", "Age_61_90", "Age_90_Plus"])


def real(path):
    data = loader.load_all(path)
    res = validator.validate_all(data, today=TODAY)
    return res, balances.calculate_balances(res.clean)


def test_real_data():
    print("\n== 4. Real sample data ==")
    res, bal = real(config.WORKBOOK_PATH)
    clean = res.clean
    sim = sample_data.simulate()                 # the generator kept its OWN running balances

    check("Customer balances match the generator's own running balances (an independent method)",
          all(close(r.Balance_Due, sim["cust_balance"][r.Customer_ID]) for r in bal.customers.itertuples()))
    check("Supplier balances match the generator's own running balances",
          all(close(r.Balance_Payable, sim["sup_balance"][r.Supplier_ID]) for r in bal.suppliers.itertuples()))

    sales = clean["sales"].assign(T=lambda d: d.Quantity * d.Unit_Price)
    paid = sales.groupby("Customer_ID").Amount_Paid.sum().add(clean["customer_payments"].groupby("Customer_ID").Amount.sum(), fill_value=0)
    bought = sales.groupby("Customer_ID").T.sum()
    ok = all(close(r.Total_Sales, bought.get(r.Customer_ID, 0)) and close(r.Total_Paid, paid.get(r.Customer_ID, 0))
             for r in bal.customers.itertuples())
    check("Total_Sales and Total_Paid equal simple grouped sums", ok)

    check("Open sale bills add up to the total receivable", close(bal.customer_bills.Remaining.sum(), bal.kpis["total_receivable"], 0.05))
    check("Open purchase bills add up to the total payable", close(bal.supplier_bills.Remaining.sum(), bal.kpis["total_payable"], 0.05))
    check("No customer has a negative balance in the sample data", (bal.customers.Balance_Due >= -0.005).all())
    check("Every open bill has an age of 0 or more days", (bal.customer_bills.Days_Old >= 0).all() and (bal.supplier_bills.Days_Old >= 0).all())
    check("Ageing buckets add up to the balance for every customer",
          all(close(sum(getattr(r, b) for b in balances.BUCKETS), max(r.Balance_Due, 0)) for r in bal.customers.itertuples()))
    check("Ageing buckets add up to the balance for every supplier",
          all(close(sum(getattr(r, b) for b in balances.BUCKETS), max(r.Balance_Payable, 0)) for r in bal.suppliers.itertuples()))
    check("Nobody is over the credit limit in the clean data", bal.kpis["over_limit_count"] == 0)
    check("Phone numbers are text, not decimals (9851000001, not 9851000001.0)",
          all("." not in str(p) for p in clean["customers"].Phone.dropna()))

    if not ERRORS_WORKBOOK_PATH.exists():
        check("Errors workbook exists", False)
        return
    res_e, bal_e = real(ERRORS_WORKBOOK_PATH)
    row = bal_e.customers.set_index("Customer_ID").loc["CUS006"]
    check("With planted errors: CUS006 (limit 20,000) is OVER LIMIT because of the accepted SAL-9007",
          "OVER LIMIT" in row.Status and row.Balance_Due > row.Credit_Limit)
    check("Rejected rows (unknown customer, overpaid...) do not change any other balance",
          all(close(bal_e.customers.set_index("Customer_ID").at[c, "Balance_Due"], bal.customers.set_index("Customer_ID").at[c, "Balance_Due"])
              for c in bal.customers.Customer_ID if c != "CUS006"))
    check("Supplier balances unchanged by the rejected purchase rows",
          all(close(a, b) for a, b in zip(bal_e.suppliers.Balance_Payable, bal.suppliers.Balance_Payable)))


def test_excel_sheets():
    print("\n== 5. Customers and Suppliers sheets in Excel ==")
    path = TMP / "writer.xlsx"
    shutil.copy2(ERRORS_WORKBOOK_PATH, path)
    before = load_workbook(path)
    typed_customers = [[c.value for c in row[:6]] for row in before[S["customers"]].iter_rows(min_row=2, max_row=9)]
    typed_suppliers = [[c.value for c in row[:5]] for row in before[S["suppliers"]].iter_rows(min_row=2, max_row=6)]
    order = before.sheetnames
    validations = len(before[S["sales"]].data_validations.dataValidation)

    res, bal = real(path)
    calc = calculator.calculate(res.clean)
    excel_writer.write_results(path, res.issues, calc.stock, bal.customers, bal.suppliers)
    excel_writer.write_results(path, res.issues, calc.stock, bal.customers, bal.suppliers)   # twice
    wb = load_workbook(path)

    ws = wb[S["customers"]]
    check("Customers: the columns the owner types (A-F) are untouched",
          [[c.value for c in row[:6]] for row in ws.iter_rows(min_row=2, max_row=9)] == typed_customers)
    table = bal.customers.set_index("Customer_ID")
    right = True
    for r in range(2, 10):
        cid = ws.cell(r, 1).value
        right &= close(ws.cell(r, 7).value, table.at[cid, "Total_Sales"]) and close(ws.cell(r, 8).value, table.at[cid, "Total_Paid"])
        right &= close(ws.cell(r, 9).value, table.at[cid, "Balance_Due"])
    check("Customers: Total_Sales, Total_Paid, Balance_Due match the calculation for all 8 rows", right)
    cus006_row = next(r for r in range(2, 10) if ws.cell(r, 1).value == "CUS006")
    check("Customers: the over-limit balance (CUS006) is coloured red", ws.cell(cus006_row, 9).fill.fgColor.rgb[-6:] == "FFC7CE")

    wsu = wb[S["suppliers"]]
    check("Suppliers: typed columns untouched",
          [[c.value for c in row[:5]] for row in wsu.iter_rows(min_row=2, max_row=6)] == typed_suppliers)
    stable = bal.suppliers.set_index("Supplier_ID")
    check("Suppliers: Total_Purchased, Total_Paid, Balance_Payable match for all 5 rows",
          all(close(wsu.cell(r, 6).value, stable.at[wsu.cell(r, 1).value, "Total_Purchased"])
              and close(wsu.cell(r, 8).value, stable.at[wsu.cell(r, 1).value, "Balance_Payable"]) for r in range(2, 7)))

    check("Sheet order unchanged and each sheet exists once", wb.sheetnames[:10] == order[:10]
          and all(wb.sheetnames.count(n) == 1 for n in wb.sheetnames))
    check("Stock_Summary and Errors sheets still written", wb[S["stock"]]["A2"].value == "P001" and config.ERRORS_SHEET in wb.sheetnames)
    check("Formulas and dropdowns survive", str(wb[S["sales"]]["G2"].value).startswith("=")
          and len(wb[S["sales"]].data_validations.dataValidation) == validations)

    broken = TMP / "broken.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, broken)
    w = load_workbook(broken)
    w[S["customers"]]["I1"] = "Renamed"
    w.save(broken)
    try:
        excel_writer.write_results(broken, res.issues, calc.stock, bal.customers, bal.suppliers)
        check("A renamed header skips that sheet with a warning instead of crashing", True)
    except Exception:
        check("A renamed header skips that sheet with a warning instead of crashing", False)


def test_credit_report():
    print("\n== 6. Credit report file ==")
    res, bal = real(config.WORKBOOK_PATH)
    out = TMP / "reports"
    path = balances.write_credit_report(bal, res.settings, out)
    check("File name is credit_report_<as-at date>.xlsx", path.name == f"credit_report_{bal.as_of:%Y-%m-%d}.xlsx" and path.exists())
    wb = load_workbook(path)
    check("Sheets: Summary, Receivables, Payables, Open_Sales, Open_Purchases",
          wb.sheetnames == ["Summary", "Receivables", "Payables", "Open_Sales", "Open_Purchases"])
    ws = wb["Receivables"]
    owing = int((bal.customers.Balance_Due > 0.005).sum())
    rows = [[c.value for c in r] for r in ws.iter_rows(min_row=2)]
    check(f"Receivables lists exactly the {owing} customers who owe money", len(rows) == owing)
    headers = [c.value for c in ws[1]]
    days = [r[headers.index("Days_Outstanding")] for r in rows]
    check("Receivables is sorted with the OLDEST unpaid bill first (who to chase first)", days == sorted(days, reverse=True))
    check("Phone numbers are in the report (so the owner can call)", all(r[headers.index("Phone")] for r in rows))
    check("Receivables balances add up to the total receivable",
          close(sum(r[headers.index("Balance_Due")] for r in rows), bal.kpis["total_receivable"], 0.05))
    check("Open_Sales sheet lists every unpaid sale", sum(1 for r in wb["Open_Sales"].iter_rows(min_row=2, max_col=1) if r[0].value) == len(bal.customer_bills))
    check("Money columns have a 2-decimal format", ws.cell(2, headers.index("Balance_Due") + 1).number_format == "#,##0.00")

    again = balances.write_credit_report(bal, res.settings, out)
    check("Running again overwrites the same file", again == path and len(list(out.glob("*.xlsx"))) == 1)

    empty = balances.calculate_balances(build(customers=[("WALKIN", "Walk-in", 0)]))
    p2 = balances.write_credit_report(empty, {"Shop_Name": "X", "Currency": "NPR"}, TMP / "empty")
    check("Nothing outstanding: report is still created and says so", load_workbook(p2)["Receivables"]["A2"].value == "Nothing outstanding")

    with mock.patch.object(balances, "_save", side_effect=PermissionError):
        try:
            balances.write_credit_report(bal, res.settings, TMP / "locked")
            check("A file open in Excel raises PermissionError (main.py reports it)", False)
        except PermissionError:
            check("A file open in Excel raises PermissionError (main.py reports it)", True)


def test_end_to_end():
    print("\n== 7. main.py ==")
    import main as app
    config.BACKUP_DIR = TMP / "backups"
    config.REPORT_DIR = TMP / "e2e_reports"
    path = TMP / "e2e.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, path)
    sys.argv = ["main.py", "--file", str(path)]
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = app.main()
    text = out.getvalue()
    check("main.py exits with 0", code == 0)
    check("Console shows credit and payables, over-limit list and chase list",
          all(t in text for t in ("CREDIT AND PAYABLES", "OVER THEIR CREDIT LIMIT", "CHASE FIRST")))
    check("Credit report created next to the sales reports", any(config.REPORT_DIR.glob("credit_report_*.xlsx")))
    ws = load_workbook(path)[S["customers"]]
    check("Customers sheet balances were written", isinstance(ws["I3"].value, (int, float)))


if __name__ == "__main__":
    try:
        test_hand_calculated()
        test_real_data()
        test_excel_sheets()
        test_credit_report()
        test_end_to_end()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print(f"\nRESULT: {results['pass']} passed, {results['fail']} failed")
    sys.exit(1 if results["fail"] else 0)