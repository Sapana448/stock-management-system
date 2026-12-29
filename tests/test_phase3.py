"""Phase 3 checks: is the generated workbook structurally correct and is the data sensible?

Run from the project root (venv active):
    python tests/test_phase3.py
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd
from openpyxl import load_workbook

from src import config
from src.sample_data import ERRORS_WORKBOOK_PATH, MAX_ROW

S = config.SHEETS
EXPECTED_SHEETS = [S[k] for k in ("products", "purchases", "sales", "stock", "customers",
                                  "customer_payments", "suppliers", "supplier_payments",
                                  "dashboard", "settings")]
EXPECTED_HEADERS = {
    S["products"]: ["Product_ID", "Product_Name", "Category", "Brand", "Unit", "Opening_Stock",
                    "Opening_Cost", "Selling_Price", "Reorder_Level", "Supplier_ID", "Status"],
    S["purchases"]: ["Purchase_ID", "Date", "Supplier_ID", "Product_ID", "Quantity", "Unit_Cost",
                     "Total_Cost", "Amount_Paid", "Invoice_No", "Product_Name", "Supplier_Name"],
    S["sales"]: ["Sale_ID", "Date", "Customer_ID", "Product_ID", "Quantity", "Unit_Price",
                 "Total_Amount", "Amount_Paid", "Payment_Type", "Product_Name", "Customer_Name"],
    S["stock"]: ["Product_ID", "Product_Name", "Category", "Unit", "Opening_Stock", "Total_In",
                 "Total_Out", "Current_Stock", "Avg_Cost", "Stock_Value", "Reorder_Level", "Status"],
    S["customers"]: ["Customer_ID", "Customer_Name", "Phone", "Address", "PAN_No", "Credit_Limit",
                     "Total_Sales", "Total_Paid", "Balance_Due"],
    S["customer_payments"]: ["Payment_ID", "Date", "Customer_ID", "Amount", "Method", "Remarks"],
    S["suppliers"]: ["Supplier_ID", "Supplier_Name", "Phone", "Address", "PAN_No",
                     "Total_Purchased", "Total_Paid", "Balance_Payable"],
    S["supplier_payments"]: ["Payment_ID", "Date", "Supplier_ID", "Amount", "Method", "Remarks"],
}

results = {"pass": 0, "fail": 0}


def check(name: str, condition: bool) -> None:
    results["pass" if condition else "fail"] += 1
    print(f"  [{'PASS' if condition else 'FAIL'}] {name}")


def read(path, sheet, id_col):
    """Read one sheet, dropping the empty pre-formatted rows."""
    return pd.read_excel(path, sheet_name=sheet).dropna(subset=[id_col]).reset_index(drop=True)


def replay_stock(products, purchases, sales):
    """Walk through time. Same day: stock-in first, then stock-out. Returns (lowest, final)."""
    stock = dict(zip(products.Product_ID, products.Opening_Stock))
    events = [(d, 0, p, q) for d, p, q in zip(purchases.Date, purchases.Product_ID, purchases.Quantity)]
    events += [(d, 1, p, -q) for d, p, q in zip(sales.Date, sales.Product_ID, sales.Quantity)]
    lowest = min(stock.values())
    for _, _, pid, qty in sorted(events, key=lambda e: (e[0], e[1])):
        stock[pid] = stock.get(pid, 0) + qty
        lowest = min(lowest, stock[pid])
    return lowest, stock


def replay_customer_balances(customers, sales, payments):
    limit = dict(zip(customers.Customer_ID, customers.Credit_Limit))
    bal = {c: 0.0 for c in limit}
    events = [(d, 0, c, t - p) for d, c, t, p in zip(sales.Date, sales.Customer_ID, sales.Total, sales.Amount_Paid)]
    events += [(d, 1, c, -a) for d, c, a in zip(payments.Date, payments.Customer_ID, payments.Amount)]
    over_limit = overpaid = False
    for _, _, cid, delta in sorted(events, key=lambda e: (e[0], e[1])):
        bal[cid] += delta
        if bal[cid] > limit[cid] + 0.01:
            over_limit = True
        if bal[cid] < -0.01:
            overpaid = True
    return over_limit, overpaid


def test_structure(path):
    print(f"\n== Structure: {path.name} ==")
    check("File exists", path.exists())
    wb = load_workbook(path)
    check("All 10 sheets exist in the right order", wb.sheetnames == EXPECTED_SHEETS)
    for sheet, headers in EXPECTED_HEADERS.items():
        actual = [c.value for c in wb[sheet][1]][:len(headers)]
        check(f"Headers correct: {sheet}", actual == headers)
    sales = wb[S["sales"]]
    check("Sales!G2 is a live Excel formula", str(sales["G2"].value).startswith("="))
    check(f"Formulas pre-filled to row {MAX_ROW}", str(sales[f"G{MAX_ROW}"].value).startswith("="))
    check("Sales has dropdown / validation rules", len(sales.data_validations.dataValidation) >= 6)
    check("Purchases has dropdown / validation rules", len(wb[S["purchases"]].data_validations.dataValidation) >= 6)
    settings = {r[0].value: r[1].value for r in wb[S["settings"]].iter_rows(min_row=2, max_row=9)}
    check("Settings has Shop_Name, VAT_Rate=13, Allow_Negative_Stock=No",
          settings.get("Shop_Name") and settings.get("VAT_Rate") == 13
          and settings.get("Allow_Negative_Stock") == "No")


def test_clean_data(path):
    print(f"\n== Clean data rules: {path.name} ==")
    prod = read(path, S["products"], "Product_ID")
    sup = read(path, S["suppliers"], "Supplier_ID")
    cus = read(path, S["customers"], "Customer_ID")
    pur = read(path, S["purchases"], "Purchase_ID")
    sal = read(path, S["sales"], "Sale_ID")
    cpay = read(path, S["customer_payments"], "Payment_ID")
    spay = read(path, S["supplier_payments"], "Payment_ID")

    # Formula columns have no stored value until Excel opens the file, so we recompute them.
    pur["Total"] = pur.Quantity * pur.Unit_Cost
    sal["Total"] = sal.Quantity * sal.Unit_Price

    check(f"20 products, 5 suppliers, 8 customers ({len(prod)}/{len(sup)}/{len(cus)})",
          (len(prod), len(sup), len(cus)) == (20, 5, 8))
    check(f"Purchases >= 25 ({len(pur)}) and Sales >= 200 ({len(sal)})", len(pur) >= 25 and len(sal) >= 200)
    check("Product categories cover cement, paint, electrical, pipes, tools",
          {"Cement", "Paint", "Electrical", "Pipes & Fittings", "Hardware Tools"} <= set(prod.Category))
    check("WALKIN customer exists", "WALKIN" in set(cus.Customer_ID))

    for name, df, col in [("Product_ID", prod, "Product_ID"), ("Purchase_ID", pur, "Purchase_ID"),
                          ("Sale_ID", sal, "Sale_ID"), ("Customer payment ID", cpay, "Payment_ID"),
                          ("Supplier payment ID", spay, "Payment_ID")]:
        check(f"No duplicate {name}", df[col].is_unique)

    check("Every Sales Product_ID / Customer_ID exists",
          sal.Product_ID.isin(prod.Product_ID).all() and sal.Customer_ID.isin(cus.Customer_ID).all())
    check("Every Purchases Product_ID / Supplier_ID exists",
          pur.Product_ID.isin(prod.Product_ID).all() and pur.Supplier_ID.isin(sup.Supplier_ID).all())
    check("Every payment points to a real customer / supplier",
          cpay.Customer_ID.isin(cus.Customer_ID).all() and spay.Supplier_ID.isin(sup.Supplier_ID).all())

    check("All quantities > 0", (pur.Quantity > 0).all() and (sal.Quantity > 0).all())
    check("Selling price is above opening cost for every product", (prod.Selling_Price > prod.Opening_Cost).all())
    check("Amount_Paid never exceeds total", (pur.Amount_Paid <= pur.Total).all() and (sal.Amount_Paid <= sal.Total).all())
    expected_type = sal.apply(lambda r: "Cash" if r.Amount_Paid >= r.Total
                              else ("Credit" if r.Amount_Paid == 0 else "Partial"), axis=1)
    check("Payment_Type matches Amount_Paid on every sale", (sal.Payment_Type == expected_type).all())
    check("No sales or purchases on Saturday (weekly holiday)",
          not (sal.Date.dt.weekday == 5).any() and not (pur.Date.dt.weekday == 5).any())
    check("Walk-in sales are always paid in full",
          (sal[sal.Customer_ID == "WALKIN"].Amount_Paid == sal[sal.Customer_ID == "WALKIN"].Total).all())

    lowest, final = replay_stock(prod, pur, sal)
    check(f"Stock never goes below zero (lowest ever: {lowest:g})", lowest >= 0)
    reorder = dict(zip(prod.Product_ID, prod.Reorder_Level))
    low = [p for p, q in final.items() if 0 < q <= reorder[p]]
    out = [p for p, q in final.items() if q <= 0]
    check(f"Demo has at least one LOW and one OUT item (LOW={low}, OUT={out})", len(low) >= 1 and len(out) >= 1)

    over_limit, overpaid = replay_customer_balances(cus, sal, cpay)
    check("No customer ever exceeds credit limit", not over_limit)
    check("No customer ever pays more than they owe", not overpaid)
    check("Several credit / partial sales exist for the customer-credit demo",
          (sal.Payment_Type != "Cash").sum() >= 30)


def test_error_data(path):
    print(f"\n== Planted errors: {path.name} ==")
    if not path.exists():
        check("Errors workbook exists (run: python -m src.sample_data --errors --force)", False)
        return
    prod = read(path, S["products"], "Product_ID")
    pur = read(path, S["purchases"], "Purchase_ID")
    sal = read(path, S["sales"], "Sale_ID")
    cpay = read(path, S["customer_payments"], "Payment_ID")
    cus = read(path, S["customers"], "Customer_ID")

    check("Duplicate Sale_ID SAL-0010 present", (sal.Sale_ID == "SAL-0010").sum() == 2)
    check("Duplicate Purchase_ID PUR-0005 present", (pur.Purchase_ID == "PUR-0005").sum() == 2)
    check("Unknown product P999 present", (sal.Product_ID == "P999").any() and (pur.Product_ID == "P999").any())
    check("Unknown customer CUS099 present", (sal.Customer_ID == "CUS099").any() and (cpay.Customer_ID == "CUS099").any())
    check("Unknown supplier SUP099 present", (pur.Supplier_ID == "SUP099").any())
    check("Negative / zero quantities present", (sal.Quantity < 0).any() and (pur.Quantity == 0).any())
    check("Impossible date present (cannot be parsed)",
          pd.to_datetime(sal.Date, errors="coerce").isna().any())

    good_sal = sal[~sal.Product_ID.eq("P999") & pd.to_datetime(sal.Date, errors="coerce").notna()].copy()
    good_sal["Date"] = pd.to_datetime(good_sal.Date)
    good_sal = good_sal[good_sal.Quantity > 0]
    good_pur = pur[pur.Product_ID.isin(prod.Product_ID)].copy()
    good_pur["Date"] = pd.to_datetime(good_pur.Date)
    good_pur = good_pur[good_pur.Quantity > 0]
    lowest, _ = replay_stock(prod, good_pur, good_sal)
    check(f"Oversell SAL-9001 makes stock negative (lowest: {lowest:g})", lowest < 0)

    row = sal[sal.Sale_ID == "SAL-9007"].iloc[0]
    limit = cus.set_index("Customer_ID").loc["CUS006", "Credit_Limit"]
    check("Credit-limit breach SAL-9007 exceeds CUS006 limit", row.Quantity * row.Unit_Price > limit)
    check("Overpayment rows present", (sal.Sale_ID == "SAL-9005").any() and (pur.Purchase_ID == "PUR-9004").any())


if __name__ == "__main__":
    test_structure(config.WORKBOOK_PATH)
    test_clean_data(config.WORKBOOK_PATH)
    test_structure(ERRORS_WORKBOOK_PATH) if ERRORS_WORKBOOK_PATH.exists() else None
    test_error_data(ERRORS_WORKBOOK_PATH)
    print(f"\nRESULT: {results['pass']} passed, {results['fail']} failed")
    sys.exit(1 if results["fail"] else 0)