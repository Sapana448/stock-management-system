"""Phase 6 checks: daily / weekly / monthly sales reports.

Run from the project root (venv active), AFTER building both workbooks:
    python -m src.sample_data --force
    python -m src.sample_data --errors --force
    python tests/test_phase6.py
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

from src import calculator, config, loader, reports, validator
from src.sample_data import ERRORS_WORKBOOK_PATH

TODAY = pd.Timestamp("2026-12-20")
TMP = Path(tempfile.mkdtemp(prefix="stock_test6_"))
results = {"pass": 0, "fail": 0}
T = pd.Timestamp


def check(name, condition):
    results["pass" if condition else "fail"] += 1
    print(f"  [{'PASS' if condition else 'FAIL'}] {name}")


def close(a, b, tol=0.01):
    return abs(a - b) <= tol


def build(sales, payments=(), opening=100, opening_cost=50):
    """One product 'A' (cost 50, never restocked) so every profit is easy to do on paper.
    sales   : (date, qty, unit_price, amount_paid, customer_id)
    payments: (date, customer_id, amount)"""
    products = pd.DataFrame([dict(Product_ID="A", Product_Name="A item", Category="Test", Unit="Piece",
                                  Opening_Stock=opening, Opening_Cost=opening_cost, Reorder_Level=5)])
    purchases = pd.DataFrame(columns=["Excel_Row", "Date", "Product_ID", "Quantity", "Unit_Cost"])
    sal = pd.DataFrame([dict(Excel_Row=i + 2, Sale_ID=f"S{i + 1:02d}", Date=T(d), Customer_ID=c, Product_ID="A",
                             Quantity=q, Unit_Price=p, Amount_Paid=paid)
                        for i, (d, q, p, paid, c) in enumerate(sales)],
                       columns=["Excel_Row", "Sale_ID", "Date", "Customer_ID", "Product_ID", "Quantity",
                                "Unit_Price", "Amount_Paid"])
    customers = pd.DataFrame([dict(Customer_ID="WALKIN", Customer_Name="Walk-in Customer"),
                              dict(Customer_ID="C1", Customer_Name="Ram Builders")])
    pay = pd.DataFrame([dict(Payment_ID=f"P{i + 1}", Date=T(d), Customer_ID=c, Amount=a)
                        for i, (d, c, a) in enumerate(payments)],
                       columns=["Payment_ID", "Date", "Customer_ID", "Amount"])
    clean = {"products": products, "purchases": purchases, "sales": sal, "customers": customers,
             "customer_payments": pay}
    return clean, calculator.calculate(clean)


SETTINGS = {"Shop_Name": "Test Shop", "Currency": "NPR", "Week_Start_Day": "Sunday"}
SALES = [
    ("2026-11-30", 3, 80, 240, "WALKIN"),   # previous month, previous week
    ("2026-12-01", 2, 80, 160, "WALKIN"),   # previous week (Sun 29 Nov - Sat 5 Dec)
    ("2026-12-06", 2, 80, 160, "WALKIN"),   # Sunday: first day of the week
    ("2026-12-07", 10, 80, 300, "C1"),      # partial: 800 total, 300 paid
    ("2026-12-10", 5, 90, 0, "C1"),         # credit: 450 total, nothing paid
    ("2026-12-12", 1, 80, 80, "WALKIN"),    # Saturday: last day of the week
    ("2026-12-13", 4, 80, 320, "WALKIN"),   # next week
]
PAYMENTS = [("2026-11-25", "C1", 50), ("2026-12-09", "C1", 200), ("2026-12-14", "C1", 100)]


def by_kind(reps):
    return {r.kind: r for r in reps}


# --------------------------------------------------------------------------------------
def test_periods():
    print("\n== 1. Period boundaries ==")
    f = reports.week_bounds
    check("Thursday 10 Dec 2026 -> week Sunday 6 Dec to Saturday 12 Dec", f("2026-12-10") == (T("2026-12-06"), T("2026-12-12")))
    check("A Sunday starts its own week", f("2026-12-06")[0] == T("2026-12-06"))
    check("A Saturday ends its week", f("2026-12-12") == (T("2026-12-06"), T("2026-12-12")))
    check("The next Sunday starts a new week", f("2026-12-13") == (T("2026-12-13"), T("2026-12-19")))
    check("Week_Start_Day = Monday: Thursday 10 Dec -> 7 Dec to 13 Dec", f("2026-12-10", "Monday") == (T("2026-12-07"), T("2026-12-13")))
    check("Week crossing a month end (Sunday 29 Nov) works", f("2026-12-02") == (T("2026-11-29"), T("2026-12-05")))
    m = reports.month_bounds
    check("December: 1 Dec to 31 Dec", m("2026-12-31") == (T("2026-12-01"), T("2026-12-31")))
    check("February in a leap year has 29 days", m("2028-02-15") == (T("2028-02-01"), T("2028-02-29")))
    check("February in a normal year has 28 days", m("2027-02-10")[1] == T("2027-02-28"))
    check("1 January", m("2026-01-01") == (T("2026-01-01"), T("2026-01-31")))


def test_hand_calculated():
    print("\n== 2. Hand-calculated report numbers ==")
    clean, calc = build(SALES, PAYMENTS)
    reps = by_kind(reports.build_all(calc, clean, SETTINGS, anchor=T("2026-12-10")))
    check("Three reports: daily, weekly, monthly", set(reps) == {"daily", "weekly", "monthly"})

    d = reps["daily"]
    check("Daily 10 Dec: 1 sale of 450, cost 250, profit 200",
          d.kpis["Transactions"] == 1 and close(d.kpis["Total_Sales"], 450) and close(d.kpis["Cost_Of_Goods"], 250)
          and close(d.kpis["Gross_Profit"], 200))
    check("Daily: 450 sold on credit, nothing paid", close(d.kpis["Paid_At_Sale"], 0) and close(d.kpis["Credit_Given"], 450))
    check("Daily: classified as Credit", d.tables["by_payment"].set_index("Payment_Type").at["Credit", "Transactions"] == 1)
    check("Daily compares with the previous day (9 Dec had no sales)", d.previous["Transactions"] == 0)
    check("Daily: the 200 payment received on 9 Dec is not counted on 10 Dec", close(d.kpis["Credit_Collected"], 0))

    w = reps["weekly"]
    k = w.kpis
    check("Weekly 6-12 Dec: 4 sales totalling 1,490", k["Transactions"] == 4 and close(k["Total_Sales"], 1490))
    check("Weekly: cost 900, profit 590, margin 39.6%", close(k["Cost_Of_Goods"], 900) and close(k["Gross_Profit"], 590)
          and close(k["Margin_Pct"], 39.6, 0.05))
    check("Weekly: average sale 372.50", close(k["Average_Sale"], 372.5))
    check("Weekly: paid at sale 540, credit given 950", close(k["Paid_At_Sale"], 540) and close(k["Credit_Given"], 950))
    check("Weekly: 200 collected on old credit; total money received 740",
          close(k["Credit_Collected"], 200) and close(k["Money_In"], 740))
    check("Weekly previous period (29 Nov-5 Dec): 2 sales, 400", w.previous["Transactions"] == 2 and close(w.previous["Total_Sales"], 400))
    check("Weekly sales 1,490 vs 400 = +272.5%", reports._change(k["Total_Sales"], w.previous["Total_Sales"]) == 272.5)
    pay = w.tables["by_payment"].set_index("Payment_Type")
    check("Weekly payment types: 2 Cash, 1 Partial, 1 Credit",
          (pay.Transactions.tolist() == [2, 1, 1]) and close(pay.at["Partial", "Due"], 500))
    check("Weekly: the 13 Dec sale (next week) is excluded", close(k["Total_Sales"], 1490))
    trend = w.tables["daily_trend"]
    check("Weekly trend has 7 rows including days with no sales (Tue, Fri)",
          len(trend) == 7 and trend.set_index("Date").at[T("2026-12-08"), "Transactions"] == 0)
    check("Weekly trend adds up to the weekly total", close(trend.Sales.sum(), k["Total_Sales"]))
    check("Weekly trend weekday names are right (6 Dec = Sunday)", trend.Weekday.iloc[0] == "Sunday" and trend.Weekday.iloc[6] == "Saturday")
    cust = w.tables["by_customer"].set_index("Customer_Name")
    check("By customer: Ram Builders bought 1,250 and still owes 950", close(cust.at["Ram Builders", "Sales"], 1250) and close(cust.at["Ram Builders", "Due"], 950))

    m = reps["monthly"]
    check("Monthly December: 6 sales, 1,970 total, profit 770",
          m.kpis["Transactions"] == 6 and close(m.kpis["Total_Sales"], 1970) and close(m.kpis["Gross_Profit"], 770))
    check("Monthly: collected 300 (200 on 9 Dec + 100 on 14 Dec); the November 50 is excluded", close(m.kpis["Credit_Collected"], 300))
    check("Monthly compares with November: 1 sale of 240, 50 collected",
          m.previous["Transactions"] == 1 and close(m.previous["Total_Sales"], 240) and close(m.previous["Credit_Collected"], 50))
    check("Monthly trend has 31 days", len(m.tables["daily_trend"]) == 31)
    check("Category shares add up to 100%", close(m.tables["by_category"].Share_Pct.sum(), 100, 0.05))
    check("Product table: 24 units sold", close(m.tables["by_product"].Qty_Sold.sum(), 24))

    check("Change % is 'n/a' when the earlier period had nothing", reports._change(450, 0) == "n/a")

    reps2 = by_kind(reports.build_all(calc, clean, SETTINGS, anchor=None))
    check("Default date = the latest day with a sale (13 Dec)", reps2["daily"].start == T("2026-12-13"))
    check("Default weekly report is then 13-19 Dec", reps2["weekly"].start == T("2026-12-13") and reps2["weekly"].end == T("2026-12-19"))

    reps3 = by_kind(reports.build_all(calc, clean, SETTINGS, anchor=T("2027-03-15")))
    z = reps3["weekly"]
    check("A period with no sales: zeros, no crash", z.kpis["Transactions"] == 0 and z.kpis["Total_Sales"] == 0 and z.kpis["Margin_Pct"] == 0)
    check("A period with no sales still has the 7 trend rows, all zero", len(z.tables["daily_trend"]) == 7 and z.tables["daily_trend"].Sales.sum() == 0)

    names = [r.filename for r in reports.build_all(calc, clean, SETTINGS, anchor=T("2026-12-10"))]
    check("File names", names == ["daily_2026-12-10.xlsx", "weekly_2026-12-06_to_2026-12-12.xlsx", "monthly_2026-12.xlsx"])


def real(path):
    data = loader.load_all(path)
    res = validator.validate_all(data, today=TODAY)
    return res, calculator.calculate(res.clean)


def test_real_data():
    print("\n== 3. Real sample data ==")
    res, calc = real(config.WORKBOOK_PATH)
    clean = res.clean
    settings = res.settings
    sal = clean["sales"].assign(Total=lambda d: d.Quantity * d.Unit_Price)
    first, last = sal.Date.min(), sal.Date.max()

    month_total, month_count, anchor = 0.0, 0, first
    while anchor <= last:
        m = by_kind(reports.build_all(calc, clean, settings, anchor=anchor))["monthly"]
        month_total += m.kpis["Total_Sales"]
        month_count += m.kpis["Transactions"]
        anchor = m.end + pd.Timedelta(days=1)
    check(f"All monthly reports add up to the grand total ({month_total:,.0f})", close(month_total, sal.Total.sum(), 1.0))
    check("... and to the number of sales", month_count == len(sal))

    week_total, week_profit, anchor = 0.0, 0.0, first
    while anchor <= last:
        w = by_kind(reports.build_all(calc, clean, settings, anchor=anchor))["weekly"]
        week_total += w.kpis["Total_Sales"]
        week_profit += w.kpis["Gross_Profit"]
        anchor = w.end + pd.Timedelta(days=1)
    check("All weekly reports add up to the grand total (no day counted twice or missed)", close(week_total, sal.Total.sum(), 1.0))
    check("... and the weekly profits add up to the calculator's total profit", close(week_profit, calc.kpis["gross_profit"], 1.0))

    day = by_kind(reports.build_all(calc, clean, settings, anchor=last))
    expected = sal[sal.Date == last]
    check("Daily report equals an independent filter of the clean sales",
          day["daily"].kpis["Transactions"] == len(expected) and close(day["daily"].kpis["Total_Sales"], expected.Total.sum()))
    check("Daily detail sheet lists every sale of the day", len(day["daily"].tables["detail"]) == len(expected))
    wk = day["weekly"]
    w_exp = sal[(sal.Date >= wk.start) & (sal.Date <= wk.end)]
    check("Weekly report equals an independent filter", close(wk.kpis["Total_Sales"], w_exp.Total.sum()))
    check("Weekly trend adds up to the weekly total", close(wk.tables["daily_trend"].Sales.sum(), wk.kpis["Total_Sales"], 0.05))
    check("Product table adds up to the weekly total", close(wk.tables["by_product"].Sales.sum(), wk.kpis["Total_Sales"], 0.05))
    check("Customer table adds up to the weekly total", close(wk.tables["by_customer"].Sales.sum(), wk.kpis["Total_Sales"], 0.05))
    check("Payment-type table adds up to the weekly total", close(wk.tables["by_payment"].Sales.sum(), wk.kpis["Total_Sales"], 0.05))
    check("Paid + Due = Sales in every report", all(
        close(r.kpis["Paid_At_Sale"] + r.kpis["Credit_Given"], r.kpis["Total_Sales"], 0.05) for r in day.values()))
    check("A Saturday never has sales in the sample data", wk.tables["daily_trend"].query("Weekday == 'Saturday'").Transactions.eq(0).all())

    if not ERRORS_WORKBOOK_PATH.exists():
        check("Errors workbook exists", False)
        return
    res_e, calc_e = real(ERRORS_WORKBOOK_PATH)
    d_e = by_kind(reports.build_all(calc_e, res_e.clean, res_e.settings, anchor=last))["daily"]
    extra = res_e.clean["sales"].query("Sale_ID == 'SAL-9007'").iloc[0]
    check("With planted errors: rejected sales are NOT in the report (only the one accepted SAL-9007 is added)",
          d_e.kpis["Transactions"] == len(expected) + 1
          and close(d_e.kpis["Total_Sales"], expected.Total.sum() + extra.Quantity * extra.Unit_Price))


def test_files():
    print("\n== 4. Excel files ==")
    clean, calc = build(SALES, PAYMENTS)
    out = TMP / "reports"
    run = reports.generate_reports(calc, clean, SETTINGS, anchor=T("2026-12-10"), out_dir=out)
    check("3 files created, none failed", len(run.files) == 3 and not run.failed)
    check("Files exist with the expected names", sorted(p.name for p in out.glob("*.xlsx")) ==
          ["daily_2026-12-10.xlsx", "monthly_2026-12.xlsx", "weekly_2026-12-06_to_2026-12-12.xlsx"])

    wb = load_workbook(out / "weekly_2026-12-06_to_2026-12-12.xlsx")
    check("Weekly sheets: Summary, By_Product, By_Customer, Daily_Trend, Sales_Detail",
          wb.sheetnames == ["Summary", "By_Product", "By_Customer", "Daily_Trend", "Sales_Detail"])
    check("Daily file has no Daily_Trend sheet", "Daily_Trend" not in load_workbook(out / "daily_2026-12-10.xlsx").sheetnames)
    ws = wb["Summary"]
    check("Summary shows shop name and report title", ws["A1"].value == "Test Shop" and "Weekly Sales Report" in ws["A2"].value)
    rows = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(6, 16)}
    check("Summary: total sales 1,490 and gross profit 590 appear in Excel",
          close(rows["Total sales"], 1490) and close(rows["Estimated gross profit"], 590))
    check("Summary: change % column shows +272.5", close(ws.cell(7, 4).value, 272.5))
    check("Sales_Detail has one row per sale in the week", sum(1 for r in wb["Sales_Detail"].iter_rows(min_row=2, max_col=1) if r[0].value) == 4)
    check("Daily_Trend has 7 rows", sum(1 for r in wb["Daily_Trend"].iter_rows(min_row=2, max_col=1) if r[0].value) == 7)
    check("Dates are real Excel dates, money has a 2-decimal format",
          wb["Sales_Detail"]["A2"].number_format == "yyyy-mm-dd" and wb["Sales_Detail"]["G2"].number_format == "#,##0.00")

    run2 = reports.generate_reports(calc, clean, SETTINGS, anchor=T("2026-12-10"), out_dir=out)
    check("Running again overwrites the same files (still exactly 3)", len(run2.files) == 3 and len(list(out.glob("*.xlsx"))) == 3)

    clean0, calc0 = build([])
    run0 = reports.generate_reports(calc0, clean0, SETTINGS, anchor=T("2026-12-10"), out_dir=TMP / "empty")
    check("No sales at all: files are still created (no crash)", len(run0.files) == 3)

    with mock.patch.object(reports, "_save", side_effect=PermissionError):
        locked = reports.generate_reports(calc, clean, SETTINGS, anchor=T("2026-12-10"), out_dir=TMP / "locked")
    check("A file open in Excel is reported as failed, not a crash", len(locked.failed) == 3 and not locked.files)


def test_end_to_end():
    print("\n== 5. main.py ==")
    import main as app
    config.BACKUP_DIR = TMP / "backups"
    config.REPORT_DIR = TMP / "e2e_reports"
    path = TMP / "e2e.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, path)

    sys.argv = ["main.py", "--file", str(path), "--date", "2026-12-10"]
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = app.main()
    check("main.py --date 2026-12-10 exits with 0", code == 0)
    check("Console lists the three reports", "SALES REPORTS" in out.getvalue() and "Weekly" in out.getvalue() and "Monthly" in out.getvalue())
    check("Report files were created in the reports folder",
          (config.REPORT_DIR / "daily_2026-12-10.xlsx").exists() and (config.REPORT_DIR / "monthly_2026-12.xlsx").exists())

    shutil.rmtree(config.REPORT_DIR)
    sys.argv = ["main.py", "--file", str(path)]
    with contextlib.redirect_stdout(io.StringIO()):
        code = app.main()
    check("Without --date the reports use the latest day with a sale", code == 0 and any(config.REPORT_DIR.glob("daily_*.xlsx")))

    sys.argv = ["main.py", "--file", str(path), "--date", "10-12-2026"]
    with contextlib.redirect_stdout(io.StringIO()):
        code = app.main()
    check("A badly written --date stops with a clear message (code 1)", code == 1)


if __name__ == "__main__":
    try:
        test_periods()
        test_hand_calculated()
        test_real_data()
        test_files()
        test_end_to_end()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print(f"\nRESULT: {results['pass']} passed, {results['fail']} failed")
    sys.exit(1 if results["fail"] else 0)