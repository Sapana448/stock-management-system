"""Phase 5 checks: stock, weighted-average cost, gross profit, Stock_Summary sheet.

Run from the project root (venv active), AFTER building both workbooks:
    python -m src.sample_data --force
    python -m src.sample_data --errors --force
    python tests/test_phase5.py
Your real workbooks are never modified: every test works on a temporary copy.
"""
import contextlib
import io
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd
from openpyxl import load_workbook

from src import calculator, config, excel_writer, loader, validator
from src.sample_data import ERRORS_WORKBOOK_PATH

S = config.SHEETS
TODAY = pd.Timestamp("2026-12-12")
TMP = Path(tempfile.mkdtemp(prefix="stock_test5_"))
results = {"pass": 0, "fail": 0}


def check(name, condition):
    results["pass" if condition else "fail"] += 1
    print(f"  [{'PASS' if condition else 'FAIL'}] {name}")


def close(a, b, tol=0.01):
    return abs(a - b) <= tol


def mini(products, purchases=(), sales=()):
    """Build the 'clean data' dictionary by hand, so every number can be checked on paper.
    products : (id, opening_stock, opening_cost, reorder_level)
    purchases: (date, id, qty, unit_cost)
    sales    : (date, id, qty, unit_price)"""
    prod = pd.DataFrame([dict(Product_ID=p[0], Product_Name=f"{p[0]} item", Category="Test", Unit="Piece",
                              Opening_Stock=p[1], Opening_Cost=p[2], Reorder_Level=p[3]) for p in products])
    pur = pd.DataFrame([dict(Excel_Row=i + 2, Date=pd.Timestamp(d), Product_ID=pid, Quantity=q, Unit_Cost=c)
                        for i, (d, pid, q, c) in enumerate(purchases)],
                       columns=["Excel_Row", "Date", "Product_ID", "Quantity", "Unit_Cost"])
    sal = pd.DataFrame([dict(Excel_Row=i + 2, Sale_ID=f"S{i + 1}", Date=pd.Timestamp(d), Customer_ID="WALKIN",
                             Product_ID=pid, Quantity=q, Unit_Price=p)
                        for i, (d, pid, q, p) in enumerate(sales)],
                       columns=["Excel_Row", "Sale_ID", "Date", "Customer_ID", "Product_ID", "Quantity", "Unit_Price"])
    return {"products": prod, "purchases": pur, "sales": sal}


def row(calc, pid):
    return calc.stock[calc.stock.Product_ID == pid].iloc[0]


# --------------------------------------------------------------------------------------
def test_hand_calculated():
    print("\n== 1. Hand-calculated examples (check these on paper!) ==")

    # Opening 10 @ 100. Buy 10 @ 120 (avg becomes 110). Sell 5 @ 150. Buy 15 @ 130 (avg becomes 120).
    c = calculator.calculate(mini([("A", 10, 100, 5)],
                                  [("2026-10-01", "A", 10, 120)],
                                  [("2026-10-02", "A", 5, 150)]))
    s = c.sales_profit.iloc[0]
    check("Average cost after buying 10@100 + 10@120 is 110", close(s.Unit_Cost, 110))
    check("Cost of goods sold = 5 x 110 = 550", close(s.Cost_Of_Goods, 550))
    check("Gross profit = 750 - 550 = 200 (margin 26.67%)", close(s.Gross_Profit, 200) and close(s.Margin_Pct, 26.67))
    check("Stock left 15, value 15 x 110 = 1,650", close(row(c, "A").Current_Stock, 15) and close(row(c, "A").Stock_Value, 1650))

    c = calculator.calculate(mini([("A", 10, 100, 5)],
                                  [("2026-10-01", "A", 10, 120), ("2026-10-03", "A", 15, 130)],
                                  [("2026-10-02", "A", 5, 150)]))
    check("After a later purchase of 15@130 the average is 3,600 / 30 = 120",
          close(row(c, "A").Avg_Cost, 120) and close(row(c, "A").Stock_Value, 3600))
    check("The earlier sale still uses the OLD average (110), not the later 120",
          close(c.sales_profit.iloc[0].Unit_Cost, 110))

    c = calculator.calculate(mini([("A", 10, 100, 5)], [("2026-10-02", "A", 10, 120)], [("2026-10-02", "A", 5, 150)]))
    check("Same day: the purchase counts BEFORE the sale (cost 110, profit 200)",
          close(c.sales_profit.iloc[0].Unit_Cost, 110) and close(c.sales_profit.iloc[0].Gross_Profit, 200))
    c = calculator.calculate(mini([("A", 10, 100, 5)], [("2026-10-02", "A", 10, 120)], [("2026-10-01", "A", 5, 150)]))
    check("Sale the day BEFORE the purchase uses the old cost (100, profit 250)",
          close(c.sales_profit.iloc[0].Unit_Cost, 100) and close(c.sales_profit.iloc[0].Gross_Profit, 250))

    c = calculator.calculate(mini([("B", 0, 0, 2)], [("2026-10-01", "B", 10, 80)], [("2026-10-02", "B", 4, 100)]))
    check("Zero opening stock: first purchase sets the cost (80), profit 4 x 20 = 80",
          close(c.sales_profit.iloc[0].Unit_Cost, 80) and close(c.sales_profit.iloc[0].Gross_Profit, 80))
    check("Stock 6, value 480", close(row(c, "B").Current_Stock, 6) and close(row(c, "B").Stock_Value, 480))

    c = calculator.calculate(mini([("A", 10, 100, 5)], [("2026-10-05", "A", 5, 200)], [("2026-10-01", "A", 10, 150)]))
    check("After restocking 5@200 the cost starts fresh: avg 200, value 1,000, status LOW (5 <= 5)",
          close(row(c, "A").Avg_Cost, 200) and close(row(c, "A").Stock_Value, 1000) and row(c, "A").Status == "LOW")
    c = calculator.calculate(mini([("A", 10, 100, 5)], [], [("2026-10-01", "A", 10, 150)]))
    check("Sold out: stock 0, value 0, status OUT, profit 10 x 50 = 500",
          row(c, "A").Current_Stock == 0 and row(c, "A").Stock_Value == 0 and row(c, "A").Status == "OUT"
          and close(c.kpis["gross_profit"], 500))

    c = calculator.calculate(mini([("K", 10.5, 100, 2)], [], [("2026-10-01", "K", 2.25, 150)]))
    check("Fractional units (kg): 10.5 - 2.25 = 8.25", close(row(c, "K").Current_Stock, 8.25))

    c = calculator.calculate(mini([("A", 10, 100, 5)], [], []))
    check("No sales at all: no crash, profit 0, margin 0",
          c.kpis["gross_profit"] == 0 and c.kpis["margin_pct"] == 0 and c.profit_by_product.empty)

    c = calculator.calculate(mini([("A", 10, 100, 5)], [], [("2026-10-01", "A", 15, 150)]))
    check("Overselling (only possible if Allow_Negative_Stock=Yes) does not crash: stock -5 shows OUT",
          close(row(c, "A").Current_Stock, -5) and row(c, "A").Status == "OUT")


def test_status_rules():
    print("\n== 2. LOW / OUT / OK boundaries ==")
    f = calculator.stock_status
    check("Stock equal to the reorder level is LOW", f(5, 5) == "LOW")
    check("One above the reorder level is OK", f(6, 5) == "OK")
    check("Zero is OUT", f(0, 5) == "OUT")
    check("Negative is OUT", f(-3, 5) == "OUT")
    check("Floating-point dust (1e-12) counts as zero", f(1e-12, 5) == "OUT")


def real(path):
    data = loader.load_all(path)
    res = validator.validate_all(data, today=TODAY)
    return res, calculator.calculate(res.clean)


def test_real_workbook():
    print("\n== 3. Real sample data ==")
    res, calc = real(config.WORKBOOK_PATH)
    clean = res.clean
    st = calc.stock.set_index("Product_ID")

    check("One stock row per product (20)", len(calc.stock) == 20)

    # Independent second method: simple totals (this is what an Excel SUMIFS would do)
    prod = clean["products"].set_index("Product_ID")
    bought = clean["purchases"].groupby("Product_ID").Quantity.sum().reindex(prod.index).fillna(0)
    sold = clean["sales"].groupby("Product_ID").Quantity.sum().reindex(prod.index).fillna(0)
    independent = prod.Opening_Stock + bought - sold
    check("Current_Stock = Opening + purchased - sold (independent method) for all 20 products",
          all(close(st.at[p, "Current_Stock"], independent[p], 1e-6) for p in prod.index))
    check("Total_In and Total_Out equal the grouped sums",
          all(close(st.at[p, "Total_In"], bought[p], 1e-6) and close(st.at[p, "Total_Out"], sold[p], 1e-6) for p in prod.index))

    opening_value = (prod.Opening_Stock * prod.Opening_Cost).sum()
    bought_value = clean["purchases"].Total_Cost.sum()
    cogs = calc.sales_profit.Cost_Of_Goods.sum()
    closing = calc.stock.Stock_Value.sum()
    check(f"Money is conserved: opening {opening_value:,.0f} + bought {bought_value:,.0f} = "
          f"cost of goods sold {cogs:,.0f} + stock now {closing:,.0f}",
          close(opening_value + bought_value, cogs + closing, 1.0))

    check("No product has negative stock", (calc.stock.Current_Stock >= 0).all())
    check("Every Status follows the rule (OUT / LOW / OK)",
          all(r.Status == calculator.stock_status(r.Current_Stock, r.Reorder_Level) for r in calc.stock.itertuples()))
    check(f"Demo shows at least one LOW and one OUT (LOW={calc.kpis['low_count']}, OUT={calc.kpis['out_count']})",
          calc.kpis["low_count"] >= 1 and calc.kpis["out_count"] >= 1)
    check("Stock value is zero exactly when stock is zero",
          ((calc.stock.Stock_Value == 0) == (calc.stock.Current_Stock <= 0)).all())

    check("One profit row per accepted sale", len(calc.sales_profit) == len(clean["sales"]))
    check("Total sales equals the sum of Quantity x Unit_Price",
          close(calc.kpis["total_sales"], (clean["sales"].Quantity * clean["sales"].Unit_Price).sum()))
    check("Gross profit = sales - cost of goods sold", close(calc.kpis["gross_profit"], calc.kpis["total_sales"] - calc.kpis["total_cogs"]))
    check(f"Margin is realistic for hardware: {calc.kpis['margin_pct']}% (between 3% and 40%)", 3 < calc.kpis["margin_pct"] < 40)
    check("Product profits add up to the total profit", close(calc.profit_by_product.Gross_Profit.sum(), calc.kpis["gross_profit"], 1.0))
    check("Profit-by-product is sorted best first",
          calc.profit_by_product.Gross_Profit.is_monotonic_decreasing)

    res_e, calc_e = real(ERRORS_WORKBOOK_PATH) if ERRORS_WORKBOOK_PATH.exists() else (None, None)
    if calc_e is None:
        check("Errors workbook exists", False)
        return
    extra = res_e.clean["sales"].query("Sale_ID == 'SAL-9007'").iloc[0]
    expected = calc.kpis["total_sales"] + extra.Quantity * extra.Unit_Price
    check("With planted errors: rejected rows are excluded (sales = clean sales + the one accepted SAL-9007)",
          close(calc_e.kpis["total_sales"], expected))


def test_stock_sheet():
    print("\n== 4. Stock_Summary sheet in Excel ==")
    src = ERRORS_WORKBOOK_PATH if ERRORS_WORKBOOK_PATH.exists() else config.WORKBOOK_PATH
    path = TMP / "writer.xlsx"
    shutil.copy2(src, path)
    original = load_workbook(path)
    order = original.sheetnames
    validations = len(original[S["sales"]].data_validations.dataValidation)

    res, calc = real(path)
    excel_writer.write_results(path, res.issues, calc.stock)
    excel_writer.write_results(path, res.issues, calc.stock)        # twice: must not duplicate anything
    wb = load_workbook(path)

    check("Stock_Summary is still in its original position", wb.sheetnames.index(S["stock"]) == order.index(S["stock"]))
    check("Each sheet exists exactly once", all(wb.sheetnames.count(n) == 1 for n in wb.sheetnames))
    ws = wb[S["stock"]]
    check("Headers match the design", [c.value for c in ws[1]][:12] == calculator.STOCK_COLUMNS)
    check("20 product rows + a total row", ws.cell(21, 1).value == "P020" and ws.cell(22, 1).value == "TOTAL STOCK VALUE")
    check("Total row is a live formula =SUM(J2:J21)", ws["J22"].value == "=SUM(J2:J21)")

    same = True
    for i, rec in enumerate(calc.stock.to_dict("records"), start=2):
        same &= ws.cell(i, 1).value == rec["Product_ID"] and close(ws.cell(i, 8).value, rec["Current_Stock"], 1e-6)
        same &= ws.cell(i, 12).value == rec["Status"]
    check("Every cell matches the calculated table", same)

    colours = {ws.cell(i, 12).value: ws.cell(i, 12).fill.fgColor.rgb[-6:] for i in range(2, 22)}
    check("Status colours: OUT red, LOW amber, OK green",
          colours.get("OUT") == "FFC7CE" and colours.get("LOW") == "FFEB9C" and colours.get("OK") == "C6EFCE")

    check("Errors sheet written too", config.ERRORS_SHEET in wb.sheetnames)
    check("Input formulas survive (Sales!G2)", str(wb[S["sales"]]["G2"].value).startswith("="))
    check("Dropdowns survive", len(wb[S["sales"]].data_validations.dataValidation) == validations)
    check("Input data untouched (Sales row count)",
          sum(1 for r in wb[S["sales"]].iter_rows(min_row=2, max_col=1) if r[0].value)
          == sum(1 for r in original[S["sales"]].iter_rows(min_row=2, max_col=1) if r[0].value))


def test_end_to_end():
    print("\n== 5. main.py end to end ==")
    import main as app
    config.BACKUP_DIR = TMP / "backups" 
    config.REPORT_DIR = TMP / "reports"
    path = TMP / "e2e.xlsx"
    shutil.copy2(config.WORKBOOK_PATH, path)

    sys.argv = ["main.py", "--file", str(path)]
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = app.main()
    text = out.getvalue()
    check("main.py exits with code 0", code == 0)
    check("Console shows alerts, headline numbers and top products",
          all(t in text for t in ("STOCK ALERTS", "HEADLINE NUMBERS", "TOP 5 PRODUCTS")))
    ws = load_workbook(path)[S["stock"]]
    check("Stock_Summary was filled in the workbook", ws["A2"].value == "P001" and ws["J22"].value == "=SUM(J2:J21)")
    check("A backup was made before changing the file", len(list((TMP / "backups").glob("e2e_*.xlsx"))) == 1)

    sys.argv = ["main.py", "--file", str(TMP / "does_not_exist.xlsx")]
    with contextlib.redirect_stdout(io.StringIO()):
        code = app.main()
    check("A missing workbook stops cleanly with code 1 (no crash)", code == 1)


if __name__ == "__main__":
    try:
        test_hand_calculated()
        test_status_rules()
        test_real_workbook()
        test_stock_sheet()
        test_end_to_end()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print(f"\nRESULT: {results['pass']} passed, {results['fail']} failed")
    sys.exit(1 if results["fail"] else 0)