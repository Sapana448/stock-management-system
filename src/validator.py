"""Checks every record. Bad rows are REJECTED and reported, never silently "fixed".

Severity:
  ERROR   -> the row is rejected and excluded from all calculations
  WARNING -> the row is kept, but the owner should look at it

Order of checks (each step uses only rows that passed the earlier steps):
  1. Suppliers, customers, products          (IDs, numbers, links)
  2. Purchases, sales, payments              (IDs, dates, links, quantities, amounts)
  3. Stock replay in date order              (blocks sales beyond available stock)
  4. Balance replay in date order            (credit limit, overpayment warnings)
"""
from collections import defaultdict
from dataclasses import dataclass

import numpy as np
import pandas as pd

from src import config
from src.logger_setup import get_logger

log = get_logger(__name__)
S = config.SHEETS

ERROR, WARNING = "ERROR", "WARNING"
PAYMENT_TYPES = {"Cash", "Credit", "Partial"}
METHODS = {"Cash", "eSewa", "Khalti", "Bank", "Cheque"}
STATUSES = {"Active", "Inactive"}
TOL = 0.005                                   # rounding tolerance for money comparisons


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
def is_blank(value) -> bool:
    return value is None or (not isinstance(value, str) and pd.isna(value))


def to_number(value):
    """Returns a float, or None if the value is not a usable number."""
    if is_blank(value) or isinstance(value, bool):
        return None
    if isinstance(value, (int, float, np.integer, np.floating)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.replace(",", "").strip())
        except ValueError:
            return None
    return None


def as_numbers(series: pd.Series) -> pd.Series:
    """A whole column as numbers, read the same way as to_number() reads one cell ('1,500' -> 1500)."""
    return pd.to_numeric(series.map(to_number), errors="coerce")


def parse_date(value):
    """Returns a pandas Timestamp (date only), or None if it is not a real date."""
    if is_blank(value):
        return None
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d"):
            try:
                return pd.Timestamp(pd.to_datetime(text, format=fmt))
            except ValueError:
                continue
        return None
    try:
        return pd.Timestamp(value).normalize()
    except (ValueError, TypeError):
        return None


class Checker:
    """Collects issues for one sheet and remembers which rows were rejected."""

    def __init__(self, sheet: str, issues: list):
        self.sheet = sheet
        self.issues = issues
        self.rejected = set()                  # Excel row numbers

    def error(self, row, record_id, rule, message):
        self.issues.append(_issue(ERROR, self.sheet, row, record_id, rule, message))
        self.rejected.add(row)

    def warn(self, row, record_id, rule, message):
        self.issues.append(_issue(WARNING, self.sheet, row, record_id, rule, message))

    # --- reusable rules ---
    def check_id(self, rec, id_col, seen):
        row, rid = rec["Excel_Row"], rec[id_col]
        if is_blank(rid):
            self.error(row, "(blank)", "MISSING_ID", f"{id_col} is empty")
            return "(blank)"
        if rid in seen:
            self.error(row, rid, "DUPLICATE_ID", f"{id_col} '{rid}' is already used in row {seen[rid]}")
        else:
            seen[rid] = row
        return rid

    def check_number(self, rec, col, rid, rule, *, positive=False, blank_ok=False):
        """Returns the number, or None if it is invalid (an ERROR is logged)."""
        value = rec[col]
        if is_blank(value):
            if blank_ok:
                return 0.0
            self.error(rec["Excel_Row"], rid, rule, f"{col} is empty")
            return None
        number = to_number(value)
        if number is None:
            self.error(rec["Excel_Row"], rid, rule, f"{col} is not a number: {value!r}")
        elif positive and number <= 0:
            self.error(rec["Excel_Row"], rid, rule, f"{col} must be greater than 0 (found {number:g})")
            return None
        elif number < 0:
            self.error(rec["Excel_Row"], rid, rule, f"{col} cannot be negative (found {number:g})")
            return None
        return number

    def check_date(self, rec, rid, today, start):
        date = parse_date(rec["Date"])
        row = rec["Excel_Row"]
        if date is None:
            self.error(row, rid, "INVALID_DATE", f"Date is missing or not a real date: {rec['Date']!r}")
        elif date > today:
            self.error(row, rid, "FUTURE_DATE", f"Date {date:%Y-%m-%d} is in the future")
        elif start is not None and date < start:
            self.warn(row, rid, "BEFORE_START", f"Date {date:%Y-%m-%d} is before System_Start_Date {start:%Y-%m-%d}")
        return date

    def check_link(self, rec, col, rid, valid_ids, what, rule):
        value = rec[col]
        if is_blank(value):
            self.error(rec["Excel_Row"], rid, rule, f"{col} is empty")
        elif value not in valid_ids:
            self.error(rec["Excel_Row"], rid, rule, f"Unknown {what} '{value}' (not in the {what} list)")

    def keep_valid(self, df):
        return df[~df["Excel_Row"].isin(self.rejected)].copy().reset_index(drop=True)


def _issue(severity, sheet, row, record_id, rule, message):
    return {"Severity": severity, "Sheet": sheet, "Excel_Row": int(row),
            "Record_ID": record_id, "Rule": rule, "Message": message}


# ----------------------------------------------------------------------------
# Step 1: master sheets
# ----------------------------------------------------------------------------
def _validate_suppliers(df, issues):
    ck, seen = Checker(S["suppliers"], issues), {}
    for rec in df.to_dict("records"):
        rid = ck.check_id(rec, "Supplier_ID", seen)
        if is_blank(rec["Supplier_Name"]):
            ck.error(rec["Excel_Row"], rid, "MISSING_VALUE", "Supplier_Name is empty")
        ck.check_number(rec, "Opening_Balance", rid, "INVALID_AMOUNT", blank_ok=True)
    clean = ck.keep_valid(df)
    clean["Opening_Balance"] = as_numbers(clean["Opening_Balance"]).fillna(0.0)
    return clean


def _validate_customers(df, issues):
    ck, seen = Checker(S["customers"], issues), {}
    for rec in df.to_dict("records"):
        rid = ck.check_id(rec, "Customer_ID", seen)
        if is_blank(rec["Customer_Name"]):
            ck.error(rec["Excel_Row"], rid, "MISSING_VALUE", "Customer_Name is empty")
        ck.check_number(rec, "Credit_Limit", rid, "INVALID_AMOUNT", blank_ok=True)
        ck.check_number(rec, "Opening_Balance", rid, "INVALID_AMOUNT", blank_ok=True)
    clean = ck.keep_valid(df)
    clean["Credit_Limit"] = as_numbers(clean["Credit_Limit"]).fillna(0.0)
    clean["Opening_Balance"] = as_numbers(clean["Opening_Balance"]).fillna(0.0)
    return clean


def _validate_products(df, suppliers, settings, issues):
    ck, seen = Checker(S["products"], issues), {}
    supplier_ids = set(suppliers["Supplier_ID"])
    for rec in df.to_dict("records"):
        row, rid = rec["Excel_Row"], ck.check_id(rec, "Product_ID", seen)
        if is_blank(rec["Product_Name"]):
            ck.error(row, rid, "MISSING_VALUE", "Product_Name is empty")
        stock = ck.check_number(rec, "Opening_Stock", rid, "INVALID_QUANTITY", blank_ok=True)
        cost = ck.check_number(rec, "Opening_Cost", rid, "INVALID_AMOUNT", blank_ok=True)
        price = ck.check_number(rec, "Selling_Price", rid, "INVALID_AMOUNT", blank_ok=True)
        ck.check_number(rec, "Reorder_Level", rid, "INVALID_QUANTITY", blank_ok=True)
        if not is_blank(rec["Status"]) and rec["Status"] not in STATUSES:
            ck.error(row, rid, "INVALID_VALUE", f"Status must be Active or Inactive, found {rec['Status']!r}")
        if not is_blank(rec["Supplier_ID"]) and rec["Supplier_ID"] not in supplier_ids:
            ck.warn(row, rid, "UNKNOWN_SUPPLIER", f"Preferred supplier '{rec['Supplier_ID']}' is not in the Suppliers sheet")
        if cost is not None and price is not None and price < cost:
            ck.warn(row, rid, "PRICE_BELOW_COST", f"Selling_Price {price:g} is below Opening_Cost {cost:g}")
    clean = ck.keep_valid(df)
    for col in ("Opening_Stock", "Opening_Cost", "Selling_Price"):
        clean[col] = as_numbers(clean[col]).fillna(0.0)
    reorder = as_numbers(clean["Reorder_Level"])
    clean["Reorder_Level"] = reorder.fillna(settings["Low_Stock_Default"])   # blank -> default
    clean["Status"] = clean["Status"].fillna("Active")
    return clean


# ----------------------------------------------------------------------------
# Step 2: transaction sheets
# ----------------------------------------------------------------------------
def _validate_purchases(df, suppliers, products, settings, today, issues):
    ck, seen = Checker(S["purchases"], issues), {}
    supplier_ids, product_ids = set(suppliers["Supplier_ID"]), set(products["Product_ID"])
    inactive = set(products.loc[products["Status"] == "Inactive", "Product_ID"])
    for rec in df.to_dict("records"):
        row, rid = rec["Excel_Row"], ck.check_id(rec, "Purchase_ID", seen)
        ck.check_date(rec, rid, today, settings["System_Start_Date"])
        ck.check_link(rec, "Supplier_ID", rid, supplier_ids, "supplier", "UNKNOWN_SUPPLIER")
        ck.check_link(rec, "Product_ID", rid, product_ids, "product", "UNKNOWN_PRODUCT")
        qty = ck.check_number(rec, "Quantity", rid, "INVALID_QUANTITY", positive=True)
        cost = ck.check_number(rec, "Unit_Cost", rid, "INVALID_AMOUNT")
        paid = ck.check_number(rec, "Amount_Paid", rid, "INVALID_AMOUNT", blank_ok=True)
        if None not in (qty, cost, paid) and paid > qty * cost + TOL:
            ck.error(row, rid, "OVERPAID", f"Amount_Paid {paid:,.2f} is more than the total {qty * cost:,.2f}")
        if rec["Product_ID"] in inactive:
            ck.warn(row, rid, "INACTIVE_PRODUCT", f"Product {rec['Product_ID']} is marked Inactive")
    return _finish_transactions(ck, df)


def _validate_sales(df, customers, products, settings, today, issues):
    ck, seen = Checker(S["sales"], issues), {}
    customer_ids, product_ids = set(customers["Customer_ID"]), set(products["Product_ID"])
    inactive = set(products.loc[products["Status"] == "Inactive", "Product_ID"])
    for rec in df.to_dict("records"):
        row, rid = rec["Excel_Row"], ck.check_id(rec, "Sale_ID", seen)
        ck.check_date(rec, rid, today, settings["System_Start_Date"])
        ck.check_link(rec, "Customer_ID", rid, customer_ids, "customer", "UNKNOWN_CUSTOMER")
        ck.check_link(rec, "Product_ID", rid, product_ids, "product", "UNKNOWN_PRODUCT")
        qty = ck.check_number(rec, "Quantity", rid, "INVALID_QUANTITY", positive=True)
        price = ck.check_number(rec, "Unit_Price", rid, "INVALID_AMOUNT")
        paid = ck.check_number(rec, "Amount_Paid", rid, "INVALID_AMOUNT", blank_ok=True)
        if None not in (qty, price, paid):
            total = qty * price
            if paid > total + TOL:
                ck.error(row, rid, "OVERPAID", f"Amount_Paid {paid:,.2f} is more than the total {total:,.2f}")
            else:
                expected = "Cash" if paid >= total - TOL else ("Credit" if paid == 0 else "Partial")
                if rec["Payment_Type"] != expected:
                    ck.warn(row, rid, "PAYMENT_TYPE",
                            f"Payment_Type is {rec['Payment_Type']!r} but the amounts say {expected!r}. "
                            f"The amounts are used.")
        if rec["Product_ID"] in inactive:
            ck.warn(row, rid, "INACTIVE_PRODUCT", f"Product {rec['Product_ID']} is marked Inactive")
    return _finish_transactions(ck, df)


def _validate_payments(df, sheet, id_col, party_col, parties, what, unknown_rule, settings, today, issues):
    ck, seen = Checker(sheet, issues), {}
    valid = set(parties[party_col])
    for rec in df.to_dict("records"):
        row, rid = rec["Excel_Row"], ck.check_id(rec, "Payment_ID", seen)
        ck.check_date(rec, rid, today, settings["System_Start_Date"])
        ck.check_link(rec, party_col, rid, valid, what, unknown_rule)
        ck.check_number(rec, "Amount", rid, "INVALID_AMOUNT", positive=True)
        if not is_blank(rec["Method"]) and rec["Method"] not in METHODS:
            ck.warn(row, rid, "INVALID_METHOD", f"Method {rec['Method']!r} is not one of {', '.join(sorted(METHODS))}")
    return _finish_transactions(ck, df)


def _finish_transactions(ck, df):
    """Keep the good rows and convert Date / number columns to proper types."""
    clean = ck.keep_valid(df)
    clean["Date"] = clean["Date"].map(parse_date)
    clean["Date"] = pd.to_datetime(clean["Date"])
    for col in ("Quantity", "Unit_Cost", "Unit_Price", "Amount_Paid", "Amount", "Total_Cost", "Total_Amount"):
        if col in clean.columns:
            clean[col] = as_numbers(clean[col])
    if "Amount_Paid" in clean.columns:
        clean["Amount_Paid"] = clean["Amount_Paid"].fillna(0.0)
    if "Unit_Cost" in clean.columns:                      # purchases: the loader could not read '1,500' style text
        clean["Total_Cost"] = clean["Quantity"] * clean["Unit_Cost"]
    if "Unit_Price" in clean.columns:                     # sales
        clean["Total_Amount"] = clean["Quantity"] * clean["Unit_Price"]
    return clean


# ----------------------------------------------------------------------------
# Step 3: stock replay (prevents sales beyond available stock)
# ----------------------------------------------------------------------------
def _check_stock(products, purchases, sales, settings, issues):
    """Walk through time. Same day: stock-in first, then stock-out.
    A sale that would push stock below zero is REJECTED and does not use up stock."""
    stock = dict(zip(products["Product_ID"], products["Opening_Stock"]))
    names = dict(zip(products["Product_ID"], products["Product_Name"]))

    events = [(r["Date"], 0, r["Excel_Row"], r) for r in purchases.to_dict("records")]
    events += [(r["Date"], 1, r["Excel_Row"], r) for r in sales.to_dict("records")]
    events.sort(key=lambda e: (e[0], e[1], e[2]))

    rejected = set()
    for date, kind, row, rec in events:
        pid = rec["Product_ID"]
        if kind == 0:
            stock[pid] += rec["Quantity"]
        elif stock[pid] - rec["Quantity"] < -TOL and not settings["Allow_Negative_Stock"]:
            rejected.add(row)
            issues.append(_issue(ERROR, S["sales"], row, rec["Sale_ID"], "OVERSELL",
                                 f"Sold {rec['Quantity']:g} of {pid} ({names[pid]}) on {date:%Y-%m-%d} "
                                 f"but only {max(stock[pid], 0):g} in stock"))
        else:
            stock[pid] -= rec["Quantity"]
    return sales[~sales["Excel_Row"].isin(rejected)].reset_index(drop=True)


# ----------------------------------------------------------------------------
# Step 4: balance replay (credit limit and overpayment warnings)
# ----------------------------------------------------------------------------
def _check_balances(charges, payments, limits, charge_sheet, payment_sheet, id_col, party_col, issues,
                    opening=None):
    """charges: rows with Total and Amount_Paid. payments: rows with Amount.
    opening = {party: opening balance}. Warns when a customer goes over their credit limit,
    or a payment is more than is owed."""
    events = []
    for r in charges.to_dict("records"):
        due = (r["Total_Amount"] if "Total_Amount" in r else r["Total_Cost"]) - r["Amount_Paid"]
        events.append((r["Date"], 0, r["Excel_Row"], r[id_col], r[party_col], due))
    for r in payments.to_dict("records"):
        events.append((r["Date"], 1, r["Excel_Row"], r["Payment_ID"], r[party_col], r["Amount"]))
    events.sort(key=lambda e: (e[0], e[1], e[2]))

    balance = defaultdict(float, opening or {})
    for date, kind, row, rid, party, amount in events:
        if kind == 0:
            balance[party] += amount
            limit = limits.get(party)
            if limit is not None and amount > TOL and balance[party] > limit + TOL:
                issues.append(_issue(WARNING, charge_sheet, row, rid, "CREDIT_LIMIT",
                                     f"{party} balance becomes {balance[party]:,.0f}, "
                                     f"above the credit limit of {limit:,.0f}"))
        else:
            if amount > balance[party] + TOL:
                issues.append(_issue(WARNING, payment_sheet, row, rid, "PAYMENT_EXCEEDS_BALANCE",
                                     f"{party} paid {amount:,.0f} but only {max(balance[party], 0):,.0f} was owed"))
            balance[party] -= amount


# ----------------------------------------------------------------------------
# Public entry point
# ----------------------------------------------------------------------------
@dataclass
class ValidationResult:
    clean: dict               # DataFrames with only the accepted rows
    issues: pd.DataFrame      # every ERROR and WARNING
    summary: pd.DataFrame     # rows read / accepted / rejected / warnings per sheet
    settings: dict

    @property
    def error_count(self) -> int:
        return int((self.issues["Severity"] == ERROR).sum()) if len(self.issues) else 0

    @property
    def warning_count(self) -> int:
        return int((self.issues["Severity"] == WARNING).sum()) if len(self.issues) else 0


def validate_all(data: dict, today=None) -> ValidationResult:
    settings = data["settings"]
    today = pd.Timestamp(today).normalize() if today is not None else pd.Timestamp.today().normalize()
    issues = []

    suppliers = _validate_suppliers(data["suppliers"], issues)
    customers = _validate_customers(data["customers"], issues)
    products = _validate_products(data["products"], suppliers, settings, issues)

    purchases = _validate_purchases(data["purchases"], suppliers, products, settings, today, issues)
    sales = _validate_sales(data["sales"], customers, products, settings, today, issues)
    cust_pay = _validate_payments(data["customer_payments"], S["customer_payments"], "Payment_ID",
                                  "Customer_ID", customers, "customer", "UNKNOWN_CUSTOMER",
                                  settings, today, issues)
    sup_pay = _validate_payments(data["supplier_payments"], S["supplier_payments"], "Payment_ID",
                                 "Supplier_ID", suppliers, "supplier", "UNKNOWN_SUPPLIER",
                                 settings, today, issues)

    sales = _check_stock(products, purchases, sales, settings, issues)

    limits = dict(zip(customers["Customer_ID"], customers["Credit_Limit"]))
    _check_balances(sales, cust_pay, limits, S["sales"], S["customer_payments"],
                    "Sale_ID", "Customer_ID", issues,
                    opening=dict(zip(customers["Customer_ID"], customers["Opening_Balance"])))
    _check_balances(purchases, sup_pay, {}, S["purchases"], S["supplier_payments"],
                    "Purchase_ID", "Supplier_ID", issues,
                    opening=dict(zip(suppliers["Supplier_ID"], suppliers["Opening_Balance"])))

    columns = ["Severity", "Sheet", "Excel_Row", "Record_ID", "Rule", "Message"]
    issues_df = pd.DataFrame(issues, columns=columns)
    if len(issues_df):
        issues_df = issues_df.sort_values(["Severity", "Sheet", "Excel_Row"],
                                          ascending=[True, True, True]).reset_index(drop=True)

    clean = {"suppliers": suppliers, "customers": customers, "products": products,
             "purchases": purchases, "sales": sales,
             "customer_payments": cust_pay, "supplier_payments": sup_pay}
    summary = _build_summary(data, clean, issues_df)

    for rec in issues_df.to_dict("records"):
        text = f"{rec['Sheet']} row {rec['Excel_Row']} [{rec['Record_ID']}] {rec['Rule']}: {rec['Message']}"
        (log.error if rec["Severity"] == ERROR else log.warning)(text)

    return ValidationResult(clean=clean, issues=issues_df, summary=summary, settings=settings)


def _build_summary(data, clean, issues_df):
    names = {"products": S["products"], "suppliers": S["suppliers"], "customers": S["customers"],
             "purchases": S["purchases"], "sales": S["sales"],
             "customer_payments": S["customer_payments"], "supplier_payments": S["supplier_payments"]}
    rows = []
    for key, sheet in names.items():
        read, accepted = len(data[key]), len(clean[key])
        warns = 0
        if len(issues_df):
            mask = (issues_df["Sheet"] == sheet) & (issues_df["Severity"] == WARNING)
            warns = int(mask.sum())
        rows.append({"Sheet": sheet, "Rows_Read": read, "Accepted": accepted,
                     "Rejected": read - accepted, "Warnings": warns})
    return pd.DataFrame(rows)