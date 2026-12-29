"""Calculates current stock, average cost, stock value and estimated gross profit.

Input : the CLEAN data from the validator (only accepted rows).
Method: replay every purchase and sale in date order (same day: purchases first) and keep,
        for each product, a running quantity and a MOVING WEIGHTED-AVERAGE COST:

            after a purchase:  avg_cost = (value of stock on hand + value bought) / (qty on hand + qty bought)
            after a sale:      avg_cost does not change; the cost of goods sold = qty sold x avg_cost

Why moving average? A sale in September must be costed with September's stock cost,
not with a price paid in December. Replaying in date order gives each sale its own correct cost.

Prices are EXCLUDING VAT, so profit is also excluding VAT.
"""
from dataclasses import dataclass

import pandas as pd

from src.logger_setup import get_logger

log = get_logger(__name__)

EPS = 1e-9          # treats 0.0000000001 as zero (floating-point dust)

STOCK_COLUMNS = ["Product_ID", "Product_Name", "Category", "Unit", "Opening_Stock", "Total_In",
                 "Total_Out", "Current_Stock", "Avg_Cost", "Stock_Value", "Reorder_Level", "Status"]
SALES_PROFIT_COLUMNS = ["Sale_ID", "Date", "Customer_ID", "Product_ID", "Product_Name", "Category",
                        "Quantity", "Unit_Price", "Total_Amount", "Unit_Cost", "Cost_Of_Goods",
                        "Gross_Profit", "Margin_Pct"]
PROFIT_BY_PRODUCT_COLUMNS = ["Product_ID", "Product_Name", "Category", "Qty_Sold", "Sales",
                             "Cost_Of_Goods", "Gross_Profit", "Margin_Pct"]


def stock_status(current: float, reorder_level: float) -> str:
    """OUT = nothing left. LOW = at or below the reorder level. Otherwise OK."""
    if current <= EPS:
        return "OUT"
    if current <= reorder_level + EPS:
        return "LOW"
    return "OK"


@dataclass
class CalculationResult:
    stock: pd.DataFrame               # one row per product (becomes the Stock_Summary sheet)
    sales_profit: pd.DataFrame        # one row per accepted sale, with its cost and profit
    profit_by_product: pd.DataFrame   # profit grouped by product, best first
    kpis: dict                        # headline numbers for the dashboard


def _receive(state: dict, qty: float, cost: float) -> None:
    """Stock comes in: update quantity, value and the weighted-average cost."""
    if state["qty"] <= EPS:                       # shelf was empty: new cost starts fresh
        state["qty"] += qty
        state["value"] = max(state["qty"], 0.0) * cost
        state["avg"] = cost
    else:
        state["qty"] += qty
        state["value"] += qty * cost
        state["avg"] = state["value"] / state["qty"]
    state["in"] += qty


def _ship(state: dict, qty: float) -> float:
    """Stock goes out at the current average cost. Returns the cost of goods sold."""
    cogs = qty * state["avg"]
    state["qty"] -= qty
    state["value"] = state["qty"] * state["avg"] if state["qty"] > EPS else 0.0
    state["out"] += qty
    return cogs


def calculate(clean: dict) -> CalculationResult:
    products, purchases, sales = clean["products"], clean["purchases"], clean["sales"]
    info = products.set_index("Product_ID")

    state = {}
    for rec in products.to_dict("records"):
        state[rec["Product_ID"]] = {
            "qty": float(rec["Opening_Stock"]),
            "value": float(rec["Opening_Stock"]) * float(rec["Opening_Cost"]),
            "avg": float(rec["Opening_Cost"]),     # used for the first sale if opening stock is 0
            "in": 0.0, "out": 0.0,
        }

    events = [(r["Date"], 0, r["Excel_Row"], r) for r in purchases.to_dict("records")]
    events += [(r["Date"], 1, r["Excel_Row"], r) for r in sales.to_dict("records")]
    events.sort(key=lambda e: (e[0], e[1], e[2]))

    sale_rows = []
    for _, kind, _, rec in events:
        pid = rec["Product_ID"]
        st = state[pid]
        if kind == 0:
            _receive(st, float(rec["Quantity"]), float(rec["Unit_Cost"]))
        else:
            unit_cost = st["avg"]
            cogs = _ship(st, float(rec["Quantity"]))
            revenue = float(rec["Quantity"]) * float(rec["Unit_Price"])
            profit = revenue - cogs
            sale_rows.append({
                "Sale_ID": rec["Sale_ID"], "Date": rec["Date"], "Customer_ID": rec["Customer_ID"],
                "Product_ID": pid, "Product_Name": info.at[pid, "Product_Name"],
                "Category": info.at[pid, "Category"], "Quantity": rec["Quantity"],
                "Unit_Price": rec["Unit_Price"], "Total_Amount": revenue,
                "Unit_Cost": unit_cost, "Cost_Of_Goods": cogs, "Gross_Profit": profit,
                "Margin_Pct": (profit / revenue * 100) if revenue else 0.0,
            })

    # --- Stock_Summary table ---
    stock_rows = []
    for rec in products.to_dict("records"):
        st = state[rec["Product_ID"]]
        current = st["qty"]
        stock_rows.append({
            "Product_ID": rec["Product_ID"], "Product_Name": rec["Product_Name"],
            "Category": rec["Category"], "Unit": rec["Unit"],
            "Opening_Stock": rec["Opening_Stock"], "Total_In": st["in"], "Total_Out": st["out"],
            "Current_Stock": round(current, 4),
            "Avg_Cost": round(st["avg"], 2),
            "Stock_Value": round(st["value"], 2) if current > EPS else 0.0,
            "Reorder_Level": rec["Reorder_Level"],
            "Status": stock_status(current, rec["Reorder_Level"]),
        })
    stock = pd.DataFrame(stock_rows, columns=STOCK_COLUMNS)
    sales_profit = pd.DataFrame(sale_rows, columns=SALES_PROFIT_COLUMNS)
    profit_by_product = _profit_by_product(sales_profit)

    total_sales = float(sales_profit["Total_Amount"].sum())
    total_cogs = float(sales_profit["Cost_Of_Goods"].sum())
    gross_profit = total_sales - total_cogs
    kpis = {
        "products": len(stock),
        "total_stock_value": round(float(stock["Stock_Value"].sum()), 2),
        "low_count": int((stock["Status"] == "LOW").sum()),
        "out_count": int((stock["Status"] == "OUT").sum()),
        "total_sales": round(total_sales, 2),
        "total_cogs": round(total_cogs, 2),
        "gross_profit": round(gross_profit, 2),
        "margin_pct": round(gross_profit / total_sales * 100, 2) if total_sales else 0.0,
    }

    for rec in stock[stock["Status"] != "OK"].to_dict("records"):
        log.warning("%s STOCK: %s %s - %g %s left (reorder level %g)", rec["Status"], rec["Product_ID"],
                    rec["Product_Name"], rec["Current_Stock"], rec["Unit"], rec["Reorder_Level"])
    log.info("Calculated: stock value %s | sales %s | estimated gross profit %s (%.1f%%)",
             f"{kpis['total_stock_value']:,.0f}", f"{kpis['total_sales']:,.0f}",
             f"{kpis['gross_profit']:,.0f}", kpis["margin_pct"])

    return CalculationResult(stock=stock, sales_profit=sales_profit,
                             profit_by_product=profit_by_product, kpis=kpis)


def _profit_by_product(sales_profit: pd.DataFrame) -> pd.DataFrame:
    if sales_profit.empty:
        return pd.DataFrame(columns=PROFIT_BY_PRODUCT_COLUMNS)
    grouped = (sales_profit.groupby(["Product_ID", "Product_Name", "Category"], as_index=False)
               .agg(Qty_Sold=("Quantity", "sum"), Sales=("Total_Amount", "sum"),
                    Cost_Of_Goods=("Cost_Of_Goods", "sum"), Gross_Profit=("Gross_Profit", "sum")))
    grouped["Margin_Pct"] = (grouped["Gross_Profit"] / grouped["Sales"] * 100).where(grouped["Sales"] > 0, 0.0)
    grouped = grouped.sort_values("Gross_Profit", ascending=False).reset_index(drop=True)
    return grouped[PROFIT_BY_PRODUCT_COLUMNS].round({"Sales": 2, "Cost_Of_Goods": 2,
                                                     "Gross_Profit": 2, "Margin_Pct": 2})