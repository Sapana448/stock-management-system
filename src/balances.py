"""Customer credit (receivables) and supplier payables.

For every customer and supplier this works out:
    total bought / sold, total paid, balance, who to chase first, how old each unpaid bill is.

How an unpaid bill is tracked (a simple "ledger"):
  * A sale or purchase that was not fully paid creates an OPEN BILL for the unpaid part.
  * A later payment settles the OLDEST open bills first (first in, first out).
  * A payment that arrives before any bill, or is larger than all open bills, is kept as an
    ADVANCE and is used up by the next bill.
An OPENING BALANCE (what the customer already owed you, or you owed the supplier, on the day you
started using this system) is the oldest open bill of all, dated on System_Start_Date.
So  balance = opening balance + total bought - total paid  always equals  (sum of open bills) - (advance).

"As at" date = the latest transaction date in the data (for a shop that enters data every day,
that is today). Age of a bill = as-at date minus the date of the sale / purchase.
"""
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from src import config
from src.logger_setup import get_logger
from src.reports import _autowidth, _write_table

log = get_logger(__name__)

TOL = 0.005
FONT = "Arial"
BUCKETS = ["Age_0_30", "Age_31_60", "Age_61_90", "Age_90_Plus"]

CUSTOMER_COLUMNS = ["Customer_ID", "Customer_Name", "Phone", "Credit_Limit", "Opening_Balance", "Total_Sales", "Total_Paid",
                    "Balance_Due", "Available_Credit", "Last_Sale_Date", "Last_Payment_Date",
                    "Oldest_Unpaid_Date", "Days_Outstanding"] + BUCKETS + ["Status"]
SUPPLIER_COLUMNS = ["Supplier_ID", "Supplier_Name", "Phone", "Opening_Balance", "Total_Purchased", "Total_Paid",
                    "Balance_Payable", "Last_Purchase_Date", "Last_Payment_Date",
                    "Oldest_Unpaid_Date", "Days_Outstanding"] + BUCKETS + ["Status"]
INVOICE_COLUMNS = ["Party_ID", "Party_Name", "Bill_ID", "Date", "Original_Due", "Remaining", "Days_Old"]

MONEY_NAMES = {"Credit_Limit", "Opening_Balance", "Total_Sales", "Total_Paid", "Balance_Due", "Available_Credit",
               "Total_Purchased", "Balance_Payable", "Original_Due", "Remaining"} | set(BUCKETS)


def bucket_for(days: int) -> str:
    if days <= 30:
        return "Age_0_30"
    if days <= 60:
        return "Age_31_60"
    if days <= 90:
        return "Age_61_90"
    return "Age_90_Plus"


# ----------------------------------------------------------------------------
# The ledger (first-in, first-out settlement of unpaid bills)
# ----------------------------------------------------------------------------
def _settle(state: dict) -> None:
    """Use the advance to pay the oldest open bills first."""
    while state["advance"] > TOL and state["open"]:
        bill = state["open"][0]
        take = min(state["advance"], bill["remaining"])
        bill["remaining"] -= take
        state["advance"] -= take
        if bill["remaining"] <= TOL:
            state["open"].pop(0)
    if state["advance"] <= TOL:
        state["advance"] = 0.0


def _run_ledger(charges: list, payments: list) -> dict:
    """charges : (date, row, bill_id, party, unpaid_amount)   payments: (date, row, party, amount)
    Returns {party: {"open": [bills], "advance": float}}"""
    events = [(d, 0, row, (bill, party, due)) for d, row, bill, party, due in charges]
    events += [(d, 1, row, (None, party, amount)) for d, row, party, amount in payments]
    events.sort(key=lambda e: (e[0], e[1], e[2]))        # same day: the bill comes before the payment

    parties = defaultdict(lambda: {"open": [], "advance": 0.0})
    for date, kind, _, (bill, party, amount) in events:
        state = parties[party]
        if kind == 0:
            if amount > TOL:
                state["open"].append({"bill": bill, "date": date, "original": amount, "remaining": amount})
        else:
            state["advance"] += amount
        _settle(state)
    return parties


# ----------------------------------------------------------------------------
# Building the tables
# ----------------------------------------------------------------------------
@dataclass
class BalanceResult:
    customers: pd.DataFrame
    suppliers: pd.DataFrame
    customer_bills: pd.DataFrame         # every unpaid sale (oldest first)
    supplier_bills: pd.DataFrame         # every unpaid purchase (oldest first)
    kpis: dict
    as_of: pd.Timestamp


def _party_table(master, id_col, name_col, extra_cols, totals, ledger, last_charge, last_payment,
                 as_of, columns, charge_date_col, status_fn, limit_col=None, opening=None):
    rows, bills = [], []
    for rec in master.to_dict("records"):
        pid = rec[id_col]
        total_charged, total_paid = totals.get(pid, (0.0, 0.0))
        opening_amount = float((opening or {}).get(pid, 0.0))
        balance = round(opening_amount + total_charged - total_paid, 2)
        state = ledger.get(pid, {"open": [], "advance": 0.0})

        ages = {b: 0.0 for b in BUCKETS}
        oldest, days_out = pd.NaT, None
        for bill in state["open"]:
            days = max((as_of - bill["date"]).days, 0)
            ages[bucket_for(days)] += bill["remaining"]
            bills.append({"Party_ID": pid, "Party_Name": rec[name_col], "Bill_ID": bill["bill"],
                          "Date": bill["date"], "Original_Due": round(bill["original"], 2),
                          "Remaining": round(bill["remaining"], 2), "Days_Old": days})
        if state["open"]:
            oldest = state["open"][0]["date"]
            days_out = max((as_of - oldest).days, 0)

        row = {id_col: pid, name_col: rec[name_col], "Phone": rec.get("Phone"),
               "Opening_Balance": round(opening_amount, 2), "Total_Paid": round(total_paid, 2), "Balance_Due" if limit_col else "Balance_Payable": balance,
               charge_date_col: last_charge.get(pid, pd.NaT), "Last_Payment_Date": last_payment.get(pid, pd.NaT),
               "Oldest_Unpaid_Date": oldest, "Days_Outstanding": days_out}
        row.update({k: round(v, 2) for k, v in ages.items()})
        for col, value in extra_cols(rec, total_charged, balance).items():
            row[col] = value
        row["Status"] = status_fn(rec, balance, days_out)
        rows.append(row)

    table = pd.DataFrame(rows).reindex(columns=columns)
    table["Days_Outstanding"] = table["Days_Outstanding"].astype("Int64")
    bill_table = pd.DataFrame(bills, columns=INVOICE_COLUMNS)
    if not bill_table.empty:
        bill_table = bill_table.sort_values(["Date", "Bill_ID"]).reset_index(drop=True)
    return table, bill_table


def _customer_status(rec, balance, days):
    flags = []
    if balance > rec["Credit_Limit"] + TOL:
        flags.append("OVER LIMIT")
    if balance > TOL and days is not None and days > config.CREDIT_DAYS:
        flags.append("OVERDUE")
    if flags:
        return " + ".join(flags)
    if balance > TOL:
        return "Owes"
    return "Advance" if balance < -TOL else "Clear"


def _supplier_status(rec, balance, days):
    if balance > TOL and days is not None and days > config.CREDIT_DAYS:
        return "OVERDUE"
    if balance > TOL:
        return "Payable"
    return "Advance" if balance < -TOL else "Clear"


def _last_dates(df, party_col):
    return df.groupby(party_col)["Date"].max().to_dict() if len(df) else {}


def _opening_balances(master: pd.DataFrame, id_col: str) -> dict:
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

    if as_of is None:
        dates = [df["Date"].max() for df in (sales, purchases, cust_pay, sup_pay) if len(df)]
        as_of = max(dates) if dates else pd.Timestamp.today().normalize()
    as_of = pd.Timestamp(as_of).normalize()

    if opening_date is None:
        firsts = [df["Date"].min() for df in (sales, purchases, cust_pay, sup_pay) if len(df)]
        opening_date = (min(firsts) - pd.Timedelta(days=1)) if firsts else as_of
    opening_date = pd.Timestamp(opening_date).normalize()
    cust_opening = _opening_balances(clean["customers"], "Customer_ID")
    sup_opening = _opening_balances(clean["suppliers"], "Supplier_ID")

    # --- customers ---
    sales = sales.assign(Total=sales["Quantity"] * sales["Unit_Price"])
    cust_totals = {}
    for cid, group in sales.groupby("Customer_ID"):
        cust_totals[cid] = [float(group["Total"].sum()), float(group["Amount_Paid"].sum())]
    for cid, amount in cust_pay.groupby("Customer_ID")["Amount"].sum().items():
        cust_totals.setdefault(cid, [0.0, 0.0])[1] += float(amount)

    charges = [(r["Date"], r["Excel_Row"], r["Sale_ID"], r["Customer_ID"], r["Total"] - r["Amount_Paid"])
               for r in sales.to_dict("records")]
    charges += [(opening_date, 0, "OPENING", cid, amount) for cid, amount in cust_opening.items()]
    payments = [(r["Date"], r["Excel_Row"], r["Customer_ID"], r["Amount"]) for r in cust_pay.to_dict("records")]
    cust_ledger = _run_ledger(charges, payments)

    def customer_extras(rec, total_sales, balance):
        return {"Credit_Limit": rec["Credit_Limit"], "Total_Sales": round(total_sales, 2),
                "Available_Credit": round(rec["Credit_Limit"] - balance, 2)}

    customers, customer_bills = _party_table(
        clean["customers"], "Customer_ID", "Customer_Name", customer_extras,
        {k: tuple(v) for k, v in cust_totals.items()}, cust_ledger,
        _last_dates(sales, "Customer_ID"), _last_dates(cust_pay, "Customer_ID"),
        as_of, CUSTOMER_COLUMNS, "Last_Sale_Date", _customer_status, limit_col=True, opening=cust_opening)

    # --- suppliers ---
    purchases = purchases.assign(Total=purchases["Quantity"] * purchases["Unit_Cost"])
    sup_totals = {}
    for sid, group in purchases.groupby("Supplier_ID"):
        sup_totals[sid] = [float(group["Total"].sum()), float(group["Amount_Paid"].sum())]
    for sid, amount in sup_pay.groupby("Supplier_ID")["Amount"].sum().items():
        sup_totals.setdefault(sid, [0.0, 0.0])[1] += float(amount)

    charges = [(r["Date"], r["Excel_Row"], r["Purchase_ID"], r["Supplier_ID"], r["Total"] - r["Amount_Paid"])
               for r in purchases.to_dict("records")]
    charges += [(opening_date, 0, "OPENING", sid, amount) for sid, amount in sup_opening.items()]
    payments = [(r["Date"], r["Excel_Row"], r["Supplier_ID"], r["Amount"]) for r in sup_pay.to_dict("records")]
    sup_ledger = _run_ledger(charges, payments)

    def supplier_extras(rec, total_purchased, balance):
        return {"Total_Purchased": round(total_purchased, 2)}

    suppliers, supplier_bills = _party_table(
        clean["suppliers"], "Supplier_ID", "Supplier_Name", supplier_extras,
        {k: tuple(v) for k, v in sup_totals.items()}, sup_ledger,
        _last_dates(purchases, "Supplier_ID"), _last_dates(sup_pay, "Supplier_ID"),
        as_of, SUPPLIER_COLUMNS, "Last_Purchase_Date", _supplier_status, limit_col=False, opening=sup_opening)

    limit = config.CREDIT_DAYS
    kpis = {
        "as_of": as_of,
        "total_receivable": round(float(customers["Balance_Due"].clip(lower=0).sum()), 2),
        "customers_owing": int((customers["Balance_Due"] > TOL).sum()),
        "receivable_overdue": round(float(customer_bills.loc[customer_bills["Days_Old"] > limit, "Remaining"].sum()), 2)
        if len(customer_bills) else 0.0,
        "over_limit_count": int(customers["Status"].str.contains("OVER LIMIT").sum()),
        "customer_advances": round(float((-customers["Balance_Due"]).clip(lower=0).sum()), 2),
        "total_payable": round(float(suppliers["Balance_Payable"].clip(lower=0).sum()), 2),
        "suppliers_owed": int((suppliers["Balance_Payable"] > TOL).sum()),
        "payable_overdue": round(float(supplier_bills.loc[supplier_bills["Days_Old"] > limit, "Remaining"].sum()), 2)
        if len(supplier_bills) else 0.0,
    }

    for rec in customers[customers["Status"].str.contains("OVER LIMIT")].to_dict("records"):
        log.warning("CREDIT LIMIT: %s %s owes %s, limit is %s", rec["Customer_ID"], rec["Customer_Name"],
                    f"{rec['Balance_Due']:,.0f}", f"{rec['Credit_Limit']:,.0f}")
    for rec in customers[customers["Status"].str.contains("OVERDUE")].to_dict("records"):
        log.warning("OVERDUE: %s %s owes %s, oldest unpaid bill is %d days old", rec["Customer_ID"],
                    rec["Customer_Name"], f"{rec['Balance_Due']:,.0f}", rec["Days_Outstanding"])
    log.info("Balances as at %s: customers owe %s, you owe suppliers %s", f"{as_of:%Y-%m-%d}",
             f"{kpis['total_receivable']:,.0f}", f"{kpis['total_payable']:,.0f}")

    return BalanceResult(customers=customers, suppliers=suppliers, customer_bills=customer_bills,
                         supplier_bills=supplier_bills, kpis=kpis, as_of=as_of)


# ----------------------------------------------------------------------------
# The credit report (Excel file in the reports folder)
# ----------------------------------------------------------------------------
def _format_table(ws, df: pd.DataFrame) -> None:
    """Number formats by column name (the table starts at row 1)."""
    for c, name in enumerate(df.columns, start=1):
        fmt = None
        if name in MONEY_NAMES:
            fmt = "#,##0.00"
        elif name == "Date" or name.endswith("_Date"):
            fmt = "yyyy-mm-dd"
        if fmt:
            for r in range(2, len(df) + 2):
                ws.cell(row=r, column=c).number_format = fmt


def _chase_order(df: pd.DataFrame, balance_col: str) -> pd.DataFrame:
    owing = df[df[balance_col] > TOL].copy()
    owing["_days"] = owing["Days_Outstanding"].fillna(-1)
    return owing.sort_values(["_days", balance_col], ascending=[False, False]).drop(columns="_days").reset_index(drop=True)


def write_credit_report(result: BalanceResult, settings: dict, out_dir: Path = None) -> Path:
    """credit_report_<date>.xlsx. Raises PermissionError if the file is open in Excel."""
    out_dir = Path(out_dir) if out_dir else config.REPORT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)
    k = result.kpis
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = settings.get("Shop_Name", "")
    ws["A1"].font = Font(name=FONT, bold=True, size=16, color="1F4E78")
    ws["A2"] = f"Credit and Payables Report - as at {result.as_of:%Y-%m-%d}"
    ws["A2"].font = Font(name=FONT, bold=True, size=12)
    ws["A3"] = (f"Currency: {settings.get('Currency', '')}   |   A bill older than {config.CREDIT_DAYS} days "
                f"is marked OVERDUE")
    ws["A3"].font = Font(name=FONT, italic=True, color="7F7F7F")

    lines = [
        ("CUSTOMERS (money you should receive)", None, None),
        ("Customers owe you in total", k["total_receivable"], "money"),
        ("   number of customers who owe", k["customers_owing"], "int"),
        (f"   of which older than {config.CREDIT_DAYS} days", k["receivable_overdue"], "money"),
        ("Customers over their credit limit", k["over_limit_count"], "int"),
        ("Advance paid by customers (you owe them goods)", k["customer_advances"], "money"),
        ("", None, None),
        ("SUPPLIERS (money you should pay)", None, None),
        ("You owe suppliers in total", k["total_payable"], "money"),
        ("   number of suppliers you owe", k["suppliers_owed"], "int"),
        (f"   of which older than {config.CREDIT_DAYS} days", k["payable_overdue"], "money"),
    ]
    row = 5
    for label, value, kind in lines:
        cell = ws.cell(row=row, column=1, value=label)
        cell.font = Font(name=FONT, size=10, bold=(value is None and bool(label)))
        if value is not None:
            v = ws.cell(row=row, column=2, value=value)
            v.number_format = "#,##0.00" if kind == "money" else "#,##0"
            v.font = Font(name=FONT, size=10)
        elif label:
            for c in (1, 2):
                ws.cell(row=row, column=c).fill = PatternFill("solid", start_color="DDEBF7")
        row += 1
    ws.cell(row=row + 1, column=1, value="Sheets: Receivables (who to chase first), Payables, Open_Sales, Open_Purchases").font = \
        Font(name=FONT, italic=True, color="7F7F7F")
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 20

    receivable_cols = ["Customer_ID", "Customer_Name", "Phone", "Balance_Due", "Credit_Limit", "Available_Credit",
                       "Oldest_Unpaid_Date", "Days_Outstanding"] + BUCKETS + ["Status"]
    payable_cols = ["Supplier_ID", "Supplier_Name", "Phone", "Balance_Payable", "Oldest_Unpaid_Date",
                    "Days_Outstanding"] + BUCKETS + ["Status"]
    sheets = [
        ("Receivables", _chase_order(result.customers, "Balance_Due")[receivable_cols]),
        ("Payables", _chase_order(result.suppliers, "Balance_Payable")[payable_cols]),
        ("Open_Sales", result.customer_bills.rename(columns={"Party_ID": "Customer_ID", "Party_Name": "Customer_Name", "Bill_ID": "Sale_ID"})),
        ("Open_Purchases", result.supplier_bills.rename(columns={"Party_ID": "Supplier_ID", "Party_Name": "Supplier_Name", "Bill_ID": "Purchase_ID"})),
    ]
    for name, df in sheets:
        sheet = wb.create_sheet(name)
        _write_table(sheet, df, 1)
        _format_table(sheet, df)
        sheet.freeze_panes = "A2"
        if not df.empty:
            sheet.auto_filter.ref = f"A1:{sheet.cell(row=1, column=len(df.columns)).column_letter}{len(df) + 1}"
        _autowidth(sheet)
        if df.empty:
            sheet.cell(row=2, column=1).value = "Nothing outstanding"

    path = out_dir / f"credit_report_{result.as_of:%Y-%m-%d}.xlsx"
    _save(wb, path)
    log.info("Report saved: %s", path.name)
    return path


def _save(wb: Workbook, path: Path) -> None:
    wb.save(path)