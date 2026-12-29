"""Phase 8 checks: charts (Matplotlib PNG files) and the Excel Dashboard sheet.

Run from the project root (venv active), AFTER building both workbooks:
    python -m src.sample_data --force
    python -m src.sample_data --errors --force
    python tests/test_phase8.py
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

import matplotlib
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import load_workbook
from PIL import Image

from src import balances, calculator, charts, config, dashboard, excel_writer, loader, reports, validator

S = config.SHEETS
TODAY = pd.Timestamp("2026-12-20")
TMP = Path(tempfile.mkdtemp(prefix="stock_test8_"))
results = {"pass": 0, "fail": 0}
T = pd.Timestamp
SETTINGS = {"Shop_Name": "Test Shop", "Currency": "NPR", "Week_Start_Day": "Sunday"}


def check(name, condition):
    results["pass" if condition else "fail"] += 1
    print(f"  [{'PASS' if condition else 'FAIL'}] {name}")


def close(a, b, tol=0.01):
    return abs(a - b) <= tol


def build(products, sales=(), customers=None):
    """Tiny but complete 'clean data'.
    products: (id, category, opening_stock, opening_cost, reorder)
    sales   : (date, product, qty, unit_price, paid, customer)"""
    prod = pd.DataFrame([dict(Product_ID=p[0], Product_Name=f"{p[0]} item", Category=p[1], Unit="Piece",
                              Opening_Stock=p[2], Opening_Cost=p[3], Reorder_Level=p[4], Status="Active")
                         for p in products])
    sal = pd.DataFrame([dict(Excel_Row=i + 2, Sale_ID=f"S{i + 1:02d}", Date=T(d), Customer_ID=c, Product_ID=p,
                             Quantity=q, Unit_Price=u, Amount_Paid=paid)
                        for i, (d, p, q, u, paid, c) in enumerate(sales)],
                       columns=["Excel_Row", "Sale_ID", "Date", "Customer_ID", "Product_ID", "Quantity",
                                "Unit_Price", "Amount_Paid"])
    pur = pd.DataFrame(columns=["Excel_Row", "Purchase_ID", "Date", "Supplier_ID", "Product_ID", "Quantity",
                                "Unit_Cost", "Amount_Paid"])
    cust = pd.DataFrame(customers or [dict(Customer_ID="WALKIN", Customer_Name="Walk-in", Phone="", Credit_Limit=0),
                                      dict(Customer_ID="C1", Customer_Name="Ram Builders", Phone="9800000001", Credit_Limit=5000)])
    sup = pd.DataFrame([dict(Supplier_ID="S1", Supplier_Name="Supplier One", Phone="9810000000")])
    cp = pd.DataFrame(columns=["Excel_Row", "Payment_ID", "Date", "Customer_ID", "Amount"])
    sp = pd.DataFrame(columns=["Excel_Row", "Payment_ID", "Date", "Supplier_ID", "Amount"])
    return {"products": prod, "purchases": pur, "sales": sal, "customers": cust, "suppliers": sup,
            "customer_payments": cp, "supplier_payments": sp}


def pipeline(clean, anchor=None):
    calc = calculator.calculate(clean)
    reps = reports.build_all(calc, clean, SETTINGS, anchor)
    bal = balances.calculate_balances(clean)
    return calc, reps, bal


PRODUCTS = [("A", "Cat1", 1000, 50, 5), ("B", "Cat2", 3, 100, 5), ("C", "Cat2", 0, 100, 2)]
SALES = [("2026-10-15", "A", 10, 80, 800, "WALKIN"),
         ("2026-12-02", "A", 20, 80, 0, "C1"),            # credit: 1,600 unpaid
         ("2026-12-10", "A", 5, 90, 450, "WALKIN"),
         ("2026-12-10", "B", 1, 150, 150, "WALKIN")]


# --------------------------------------------------------------------------------------
def test_chart_data():
    print("\n== 1. Numbers behind the charts (hand-calculated) ==")
    clean = build(PRODUCTS, SALES)
    calc, reps, bal = pipeline(clean)
    d = charts.build_chart_data(calc, clean, SETTINGS, bal, reps)

    check("Report day = the latest day with a sale (10 Dec)", d["anchor"] == T("2026-12-10"))
    m = d["monthly"]
    check("Monthly chart starts at the first month with a sale and has no gaps: Oct, Nov, Dec",
          m.Month.tolist() == ["Oct 2026", "Nov 2026", "Dec 2026"])
    check("Monthly sales 800 / 0 / 2,200", m.Sales.tolist() == [800.0, 0.0, 2200.0])
    check("Monthly gross profit 300 / 0 / 850", m.Gross_Profit.tolist() == [300.0, 0.0, 850.0])

    day = d["daily30"]
    check("Daily chart covers exactly 30 days ending on the report day",
          len(day) == 30 and day.Date.iloc[0] == T("2026-11-11") and day.Date.iloc[-1] == T("2026-12-10"))
    check("Daily chart: 600 on 10 Dec, 1,600 on 2 Dec, the October sale is outside the window",
          day.set_index("Date").at[T("2026-12-10"), "Sales"] == 600 and day.set_index("Date").at[T("2026-12-02"), "Sales"] == 1600
          and day.Sales.sum() == 2200)

    check("Category chart (this month): Cat1 2,050, Cat2 150", d["category"].set_index("Category").Sales.to_dict() == {"Cat1": 2050.0, "Cat2": 150.0})
    check("Top products: A (2,050) then B (150)", d["products"].Product_Name.tolist() == ["A item", "B item"])
    check("Stock status: 1 OK, 1 LOW, 1 OUT", d["stock_status"].set_index("Status").Count.to_dict() == {"OK": 1, "LOW": 1, "OUT": 1})
    check("Ageing: the 1,600 unpaid bill is 8 days old", d["ageing"].Amount.tolist() == [1600.0, 0.0, 0.0, 0.0])

    # more than 12 months of history: only the latest 12 are shown
    long_sales = [(f"{2025 + (m // 12)}-{m % 12 + 1:02d}-01", "A", 1, 80, 80, "WALKIN") for m in range(20)]
    clean2 = build([("A", "Cat1", 1000, 50, 5)], long_sales)
    calc2, reps2, bal2 = pipeline(clean2)
    d2 = charts.build_chart_data(calc2, clean2, SETTINGS, bal2, reps2)
    check("With 20 months of data the chart shows the latest 12", len(d2["monthly"]) == 12 and d2["monthly"].Month.iloc[-1] == "Aug 2026")

    real_res, real_calc = _real(config.WORKBOOK_PATH)
    clean_r = real_res.clean
    calc_r, reps_r, bal_r = real_calc
    dr = charts.build_chart_data(calc_r, clean_r, real_res.settings, bal_r, reps_r)
    sal = clean_r["sales"].assign(Total=lambda x: x.Quantity * x.Unit_Price)
    window = sal[(sal.Date >= dr["anchor"] - pd.Timedelta(days=29)) & (sal.Date <= dr["anchor"])]
    check("Real data: daily chart equals an independent filter of the sales", close(dr["daily30"].Sales.sum(), window.Total.sum(), 0.05))
    check("Real data: monthly chart adds up to the grand total", close(dr["monthly"].Sales.sum(), sal.Total.sum(), 1.0))
    check("Real data: the latest month on the chart equals the monthly report", close(dr["monthly"].Sales.iloc[-1], reps_r[2].kpis["Total_Sales"], 0.05))
    check("Real data: stock-status counts add up to the 20 products", dr["stock_status"].Count.sum() == 20)
    check("Real data: ageing adds up to the total receivable", close(dr["ageing"].Amount.sum(), bal_r.kpis["total_receivable"], 0.05))


def _real(path):
    data = loader.load_all(path)
    res = validator.validate_all(data, today=TODAY)
    calc = calculator.calculate(res.clean)
    reps = reports.build_all(calc, res.clean, res.settings)
    bal = balances.calculate_balances(res.clean)
    return res, (calc, reps, bal)


def test_pngs():
    print("\n== 2. PNG chart files ==")
    check("Matplotlib draws to files only (Agg backend, no pop-up windows)", matplotlib.get_backend().lower() == "agg")
    clean = build(PRODUCTS, SALES)
    calc, reps, bal = pipeline(clean)
    data = charts.build_chart_data(calc, clean, SETTINGS, bal, reps)
    out = TMP / "charts"
    made = charts.generate_charts(data, out)
    expected = {"monthly", "daily30", "category", "products", "stock_status", "ageing"}
    check("All 6 charts were made", set(made) == expected and len(list(out.glob("*.png"))) == 6)

    ok_png, ok_size, ok_content = True, True, True
    for path in made.values():
        ok_png &= path.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
        with Image.open(path) as img:
            ok_size &= img.size == (720, 360)
            ok_content &= len(img.convert("RGB").getcolors(maxcolors=100000)) > 10      # not a blank picture
    check("Every file is a real PNG", ok_png)
    check("Every chart is 720 x 360 pixels", ok_size)
    check("No chart is blank", ok_content)

    again = charts.generate_charts(data, out)
    check("Running again overwrites (still exactly 6 files)", len(again) == 6 and len(list(out.glob("*.png"))) == 6)

    empty = build(PRODUCTS, [])
    calc_e, reps_e, bal_e = pipeline(empty)
    data_e = charts.build_chart_data(calc_e, empty, SETTINGS, bal_e, reps_e)
    made_e = charts.generate_charts(data_e, TMP / "empty_charts")
    check("No sales at all: 6 'No data yet' charts, no crash", len(made_e) == 6)

    with mock.patch.object(charts, "draw_daily", side_effect=RuntimeError("boom")):
        broken = charts.generate_charts(data, TMP / "broken_charts")
    check("One chart failing does not stop the others (5 of 6 made)", len(broken) == 5 and "daily30" not in broken)
    check("No figure is left open in memory after a failure", plt.get_fignums() == [])


def test_dashboard_data():
    print("\n== 3. Dashboard cards and tables ==")
    clean = build(PRODUCTS, SALES)
    calc, reps, bal = pipeline(clean)
    dash = dashboard.build_dashboard(calc, clean, SETTINGS, reps, bal)
    check("8 cards", len(dash.cards) == 8)
    first = dash.cards[0]
    check("Card 1: sales on 10 Dec = 600, 2 sales, profit 250",
          first["label"] == "SALES ON 10 DEC 2026" and first["value"] == "NPR 600" and "2 sales" in first["sub"] and "NPR 250" in first["sub"])
    check("Card 2: December sales 2,200", dash.cards[1]["value"] == "NPR 2,200")
    check("Card 3: gross profit 850 (green)", dash.cards[2]["value"] == "NPR 850" and dash.cards[2]["level"] == "green")
    check("Card 4: money received this month = 600 (the 1,600 credit is not received yet)", dash.cards[3]["value"] == "NPR 600")
    check("Card 5: stock value = 965 x 50 + 2 x 100 = 48,450", dash.cards[4]["value"] == "NPR 48,450")
    check("Card 6: '1 LOW | 1 OUT' and red", dash.cards[5]["value"] == "1 LOW  |  1 OUT" and dash.cards[5]["level"] == "red")
    check("Card 7: customers owe 1,600", dash.cards[6]["value"] == "NPR 1,600" and dash.cards[6]["level"] == "normal")
    check("Card 8: you owe suppliers 0", dash.cards[7]["value"] == "NPR 0")

    check("Low-stock table: OUT item first, then LOW", dash.low_stock.Status.tolist() == ["OUT", "LOW"] and dash.low_stock.Product_ID.tolist() == ["C", "B"])
    check("Debtors table: Ram Builders owes 1,600", dash.debtors.Customer_Name.tolist() == ["Ram Builders"] and close(dash.debtors.Balance_Due.iloc[0], 1600))
    check("Top products table: A then B", dash.products.Product_Name.tolist() == ["A item", "B item"])
    check("Suppliers table is empty (nothing owed)", dash.suppliers.empty)

    fine = build([("A", "Cat1", 1000, 50, 5)], SALES[:1])
    calc2, reps2, bal2 = pipeline(fine)
    d2 = dashboard.build_dashboard(calc2, fine, SETTINGS, reps2, bal2)
    check("Stock card is GREEN when nothing is low", d2.cards[5]["level"] == "green" and "above reorder level" in d2.cards[5]["sub"])

    over = build(PRODUCTS, SALES, customers=[dict(Customer_ID="WALKIN", Customer_Name="Walk-in", Phone="", Credit_Limit=0),
                                             dict(Customer_ID="C1", Customer_Name="Ram Builders", Phone="9800000001", Credit_Limit=100)])
    calc3, reps3, bal3 = pipeline(over)
    d3 = dashboard.build_dashboard(calc3, over, SETTINGS, reps3, bal3)
    check("Customers card is RED when someone is over the credit limit", d3.cards[6]["level"] == "red" and "over limit" in d3.cards[6]["sub"])

    today = pd.Timestamp.today().normalize()
    live = build(PRODUCTS, [(today, "A", 1, 80, 80, "WALKIN")])
    calc4, reps4, bal4 = pipeline(live)
    d4 = dashboard.build_dashboard(calc4, live, SETTINGS, reps4, bal4)
    check("When the report day is today, card 1 says SALES TODAY", d4.cards[0]["label"] == "SALES TODAY")

    res, (calc_r, reps_r, bal_r) = _real(config.WORKBOOK_PATH)
    dr = dashboard.build_dashboard(calc_r, res.clean, res.settings, reps_r, bal_r)
    check("Real data: card 2 equals the monthly report", dr.cards[1]["value"] == f"NPR {reps_r[2].kpis['Total_Sales']:,.0f}")
    check("Real data: stock card matches Stock_Summary counts", dr.cards[5]["value"] == f"{calc_r.kpis['low_count']} LOW  |  {calc_r.kpis['out_count']} OUT")
    check("Real data: debtors are sorted oldest bill first", dr.debtors.Days_Outstanding.is_monotonic_decreasing)


def test_excel_sheet():
    print("\n== 4. Dashboard sheet in Excel ==")
    path = TMP / "dash.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, path)
    before = load_workbook(path)
    order = before.sheetnames
    validations = len(before[S["sales"]].data_validations.dataValidation)

    res, (calc, reps, bal) = _real(path)
    data = charts.build_chart_data(calc, res.clean, res.settings, bal, reps)
    images = charts.generate_charts(data, TMP / "dash_charts")
    dash = dashboard.build_dashboard(calc, res.clean, res.settings, reps, bal, images)
    excel_writer.write_results(path, res.issues, calc.stock, bal.customers, bal.suppliers, dash)
    excel_writer.write_results(path, res.issues, calc.stock, bal.customers, bal.suppliers, dash)   # twice

    wb = load_workbook(path)
    ws = wb[S["dashboard"]]
    check("Dashboard sheet exists once, in its original position",
          wb.sheetnames.count(S["dashboard"]) == 1 and wb.sheetnames.index(S["dashboard"]) == order.index(S["dashboard"]))
    check("Shop name and subtitle", ws["A1"].value == res.settings["Shop_Name"] and "Dashboard" in ws["A2"].value)
    merged = {str(r) for r in ws.merged_cells.ranges}
    check("8 cards laid out in a 4 x 2 grid", all(a in merged for a in ("A5:C5", "D6:F6", "G7:I7", "J5:L5", "A9:C9", "J11:L11")))
    check("Card values are in the sheet", ws["A6"].value == dash.cards[0]["value"] and ws["J10"].value == dash.cards[7]["value"])
    check("Low-stock first row is the OUT product", ws["A15"].value == dash.low_stock.Product_Name.iloc[0] and ws["F15"].value == "OUT")
    check("All 6 charts are embedded (and still 6 after running twice)", len(ws._images) == 6)
    check("Page set up for printing: landscape, 3 pages, gridlines off",
          ws.page_setup.orientation == "landscape" and len(ws.row_breaks.brk) == 2 and ws.sheet_view.showGridLines is False)

    check("Stock_Summary, Customers balances and Errors sheets still written",
          wb[S["stock"]]["A2"].value == "P001" and isinstance(wb[S["customers"]]["I3"].value, (int, float))
          and config.ERRORS_SHEET in wb.sheetnames)
    check("Formulas and dropdowns survive", str(wb[S["sales"]]["G2"].value).startswith("=")
          and len(wb[S["sales"]].data_validations.dataValidation) == validations)

    partial = {k: v for k, v in images.items() if k not in ("monthly", "ageing")}
    dash2 = dashboard.build_dashboard(calc, res.clean, res.settings, reps, bal, partial)
    excel_writer.write_results(path, res.issues, calc.stock, bal.customers, bal.suppliers, dash2)
    ws2 = load_workbook(path)[S["dashboard"]]
    check("Missing charts: 4 images and a clear message where the others should be",
          len(ws2._images) == 4 and "could not be drawn" in str(ws2["A33"].value) and "could not be drawn" in str(ws2["G63"].value))


def test_end_to_end():
    print("\n== 5. main.py ==")
    import main as app
    config.BACKUP_DIR = TMP / "backups"
    config.REPORT_DIR = TMP / "e2e_reports"
    path = TMP / "e2e.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, path)

    sys.argv = ["main.py", "--file", str(path)]
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = app.main()
    check("main.py exits with 0", code == 0)
    check("Console reports '6 of 6 charts drawn'", "DASHBOARD: 6 of 6" in out.getvalue())
    check("6 PNG files in reports/charts", len(list((config.REPORT_DIR / "charts").glob("*.png"))) == 6)
    check("The workbook's Dashboard has the 6 images", len(load_workbook(path)[S["dashboard"]]._images) == 6)

    sys.argv = ["main.py", "--file", str(path), "--date", "2026-08-01"]
    with contextlib.redirect_stdout(io.StringIO()):
        code = app.main()
    ws = load_workbook(path)[S["dashboard"]]
    check("A date before any sales (1 Aug): works, dashboard shows zeros and 'No data' charts", code == 0 and ws["A6"].value == "NPR 0")

    sys.argv = ["main.py", "--file", str(path)]
    out = io.StringIO()
    with mock.patch.object(charts, "draw_monthly", side_effect=RuntimeError("boom")), contextlib.redirect_stdout(out):
        code = app.main()
    ws = load_workbook(path)[S["dashboard"]]
    check("A chart that fails to draw never stops the run (exit 0, '5 of 6', message in the sheet)",
          code == 0 and "DASHBOARD: 5 of 6" in out.getvalue() and "could not be drawn" in str(ws["A33"].value))


if __name__ == "__main__":
    try:
        test_chart_data()
        test_pngs()
        test_dashboard_data()
        test_excel_sheet()
        test_end_to_end()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print(f"\nRESULT: {results['pass']} passed, {results['fail']} failed")
    sys.exit(1 if results["fail"] else 0)