"""Builds the Excel workbook: structure, dropdowns, formulas and fictional sample data.

Run from the project root (venv active):
    python -m src.sample_data --force      -> clean sample workbook   (data/stock_system.xlsx)
    python -m src.sample_data --errors     -> sample workbook with deliberately planted mistakes
                                              (data/stock_system_with_errors.xlsx)
    python -m src.sample_data --blank      -> EMPTY template for a real shop (add --output PATH
                                              to save it somewhere else, --force to overwrite)

All shop, customer and supplier names, phone numbers and PAN numbers are FICTIONAL.
"""
import argparse
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from src import config
from src.logger_setup import get_logger

log = get_logger(__name__)

# ----------------------------------------------------------------------------
# Constants
# ----------------------------------------------------------------------------
SEED = 42                          # same seed = same sample data every time
START_DATE = date(2026, 9, 15)
END_DATE = date(2026, 12, 10)
MAX_ROW = 2000                     # formulas and dropdowns are pre-filled down to this row
FONT = "Arial"

ERRORS_WORKBOOK_PATH = config.DATA_DIR / "stock_system_with_errors.xlsx"
PLANTED_ERRORS_FILE = config.DATA_DIR / "planted_errors.txt"

# ----------------------------------------------------------------------------
# Master data
# (Product_ID, Name, Category, Brand, Unit, Opening_Stock, Opening_Cost,
#  Selling_Price, Reorder_Level, Supplier_ID)
# Prices are illustrative, not real market prices.
# ----------------------------------------------------------------------------
PRODUCTS = [
    ("P001", "Ambe Cement 50kg", "Cement", "Ambe", "Bag", 80, 880, 960, 40, "SUP001"),
    ("P002", "Shivam Cement 50kg", "Cement", "Shivam", "Bag", 70, 860, 940, 40, "SUP001"),
    ("P003", "Asian Paints Apcolite Emulsion 4L", "Paint", "Asian Paints", "Piece", 14, 2900, 3400, 8, "SUP002"),
    ("P004", "Asian Paints Apcolite Emulsion 20L", "Paint", "Asian Paints", "Piece", 6, 12800, 14500, 4, "SUP002"),
    ("P005", "Berger Luxury Silk 1L", "Paint", "Berger", "Piece", 22, 780, 950, 12, "SUP002"),
    ("P006", "Nerolac White Primer 4L", "Paint", "Nerolac", "Piece", 12, 1850, 2200, 6, "SUP002"),
    ("P007", "Havells Wire 1.5mm 90m Coil", "Electrical", "Havells", "Coil", 16, 3300, 3900, 8, "SUP003"),
    ("P008", "Havells Wire 2.5mm 90m Coil", "Electrical", "Havells", "Coil", 16, 5200, 6000, 8, "SUP003"),
    ("P009", "Polycab Wire 4mm 90m Coil", "Electrical", "Polycab", "Coil", 8, 8400, 9500, 4, "SUP003"),
    ("P010", "Havells MCB 16A", "Electrical", "Havells", "Piece", 36, 380, 520, 20, "SUP003"),
    ("P011", "PVC Pipe 1 inch 6m", "Pipes & Fittings", "Gorkha PVC", "Piece", 45, 520, 680, 25, "SUP004"),
    ("P012", "PVC Pipe 2 inch 6m", "Pipes & Fittings", "Gorkha PVC", "Piece", 28, 1250, 1600, 15, "SUP004"),
    ("P013", "PPR Pipe 25mm 4m", "Pipes & Fittings", "Narayani", "Piece", 35, 360, 480, 20, "SUP004"),
    ("P014", "GI Elbow 1 inch", "Pipes & Fittings", "Narayani", "Piece", 80, 85, 130, 40, "SUP004"),
    ("P015", "Brass Ball Valve 1/2 inch", "Pipes & Fittings", "Narayani", "Piece", 26, 320, 450, 15, "SUP004"),
    ("P016", "Stanley Claw Hammer 500g", "Hardware Tools", "Stanley", "Piece", 12, 650, 850, 6, "SUP005"),
    ("P017", "Stanley Screwdriver Set 6pc", "Hardware Tools", "Stanley", "Box", 10, 780, 1050, 5, "SUP005"),
    ("P018", "Bosch Drill Machine 13mm", "Hardware Tools", "Bosch", "Piece", 5, 4600, 5600, 3, "SUP005"),
    ("P019", "Measuring Tape 5m", "Hardware Tools", "Taparia", "Piece", 24, 180, 260, 12, "SUP005"),
    ("P020", "Iron Nails 2.5 inch", "Hardware Tools", "Local", "Kg", 100, 115, 150, 50, "SUP005"),
]

# (Supplier_ID, Name, Phone, Address, PAN_No)
SUPPLIERS = [
    ("SUP001", "Everest Cement Suppliers", "9841000001", "Birgunj", "301000001"),
    ("SUP002", "Himal Paint House", "9841000002", "Kathmandu", "301000002"),
    ("SUP003", "Gorkha Electricals Pvt. Ltd.", "9841000003", "Kathmandu", "301000003"),
    ("SUP004", "Narayani Pipe Industries", "9841000004", "Narayangarh", "301000004"),
    ("SUP005", "Siddhartha Hardware Wholesale", "9841000005", "Bhairahawa", "301000005"),
]

# (Customer_ID, Name, Phone, Address, PAN_No, Credit_Limit)
CUSTOMERS = [
    ("WALKIN", "Walk-in Customer", "", "", "", 0),
    ("CUS001", "Ram Bahadur Construction", "9851000001", "Ward 3, Bazar Road", "601000001", 300000),
    ("CUS002", "Sita Electricals", "9851000002", "Ward 5, Main Chowk", "601000002", 150000),
    ("CUS003", "Gopal Plumbing Works", "9851000003", "Ward 7, Highway Road", "", 100000),
    ("CUS004", "Hari Krishna Builders", "9851000004", "Ward 2, Ring Road", "601000004", 400000),
    ("CUS005", "Mina Paint & Decor", "9851000005", "Ward 4, Market Line", "601000005", 80000),
    ("CUS006", "Binod Thapa", "9851000006", "Ward 9, Tole Road", "", 20000),
    ("CUS007", "Nepal Home Developers Pvt. Ltd.", "9851000007", "Ward 1, Industrial Area", "601000007", 500000),
]

SETTINGS = [
    ("Shop_Name", "Sharma Hardware & Traders", "Shop name shown on reports (fictional sample)"),
    ("Currency", "NPR", "Currency used everywhere"),
    ("VAT_Rate", 13, "VAT percent. Prices in this workbook are EXCLUDING VAT"),
    ("Low_Stock_Default", 20, "Used when a product has no Reorder_Level"),
    ("Backup_Keep_Count", 30, "How many backup files to keep"),
    ("Allow_Negative_Stock", "No", "Yes / No. 'No' blocks sales beyond available stock"),
    ("System_Start_Date", START_DATE, "Date from which transactions are recorded"),
    ("Week_Start_Day", "Sunday", "Weekly reports start on this day (Saturday is the weekly holiday)"),
]

# ----------------------------------------------------------------------------
# Sales behaviour used by the generator
# pid: (popularity, retail_min_qty, retail_max_qty, bulk_factor)
# ----------------------------------------------------------------------------
SALES_PROFILE = {
    "P001": (12, 2, 12, 5), "P002": (9, 2, 12, 5),
    "P003": (5, 1, 3, 1), "P004": (1.5, 1, 1, 1), "P005": (6, 1, 4, 2), "P006": (3, 1, 2, 1),
    "P007": (6, 1, 3, 2), "P008": (6, 1, 3, 2), "P009": (2, 1, 2, 1), "P010": (7, 2, 8, 3),
    "P011": (7, 2, 8, 3), "P012": (4, 1, 4, 2), "P013": (5, 2, 6, 3), "P014": (8, 4, 20, 4),
    "P015": (4, 1, 5, 2),
    "P016": (3, 1, 3, 1), "P017": (2.5, 1, 2, 1), "P018": (1, 1, 1, 1), "P019": (4, 1, 3, 1),
    "P020": (6, 2, 15, 4),
}
CUSTOMER_WEIGHT = {"WALKIN": 40, "CUS001": 9, "CUS002": 9, "CUS003": 8,
                   "CUS004": 8, "CUS005": 7, "CUS006": 4, "CUS007": 6}
CUSTOMER_PREF = {"CUS001": "Cement", "CUS002": "Electrical", "CUS003": "Pipes & Fittings",
                 "CUS004": "Cement", "CUS005": "Paint", "CUS007": "Cement"}
BULK_CUSTOMERS = {"CUS001", "CUS004", "CUS007"}

# After these dates the product is NOT restocked and sells 6x faster,
# so the demo ends with LOW / OUT stock alerts.
NO_RESTOCK_AFTER = {"P003": date(2026, 11, 1), "P005": date(2026, 11, 25),
                    "P009": date(2026, 10, 20), "P018": date(2026, 11, 15)}


def round_price(value: float) -> int:
    """Round to a shop-style price: nearest 5 above 100, nearest 1 below."""
    return int(round(value)) if value < 100 else int(round(value / 5.0) * 5)


# ----------------------------------------------------------------------------
# Transaction simulator (day by day, so stock can never go negative)
# ----------------------------------------------------------------------------
def simulate(seed: int = SEED) -> dict:
    rng = random.Random(seed)
    prod = {p[0]: p for p in PRODUCTS}
    pids = list(prod)
    stock = {pid: p[5] for pid, p in prod.items()}
    cust_limit = {c[0]: c[5] for c in CUSTOMERS}
    cust_balance = {c[0]: 0 for c in CUSTOMERS}
    sup_balance = {s[0]: 0 for s in SUPPLIERS}
    last_purchase, invoices = {}, {}
    purchases, sales, cust_payments, sup_payments = [], [], [], []

    day = START_DATE
    while day <= END_DATE:
        if day.weekday() == 5:                       # Saturday = weekly holiday
            day += timedelta(days=1)
            continue
        drift = 1 + 0.0004 * (day - START_DATE).days   # slow price inflation

        # 1) Restock products that are running low
        for pid, p in prod.items():
            stop = NO_RESTOCK_AFTER.get(pid)
            if stop and day > stop:
                continue
            recent = pid in last_purchase and (day - last_purchase[pid]).days < 10
            if stock[pid] <= p[8] * 1.5 and not recent:
                qty = p[8] * rng.choice([2, 3, 4])
                cost = round_price(p[6] * (drift + rng.uniform(-0.01, 0.01)))
                total = qty * cost
                sup = p[9]
                if (sup, day) not in invoices:
                    invoices[(sup, day)] = f"INV-{5500 + len(invoices) + 1}"
                r = rng.random()
                if r < 0.5:
                    paid = total
                elif r < 0.8:
                    paid = int(round(total * rng.choice([0.4, 0.5, 0.6]), -2))
                else:
                    paid = 0
                purchases.append((f"PUR-{len(purchases) + 1:04d}", day, sup, pid,
                                  qty, cost, paid, invoices[(sup, day)]))
                stock[pid] += qty
                sup_balance[sup] += total - paid
                last_purchase[pid] = day

        # 2) Sales
        for _ in range(rng.choice([1, 2, 3, 3, 4, 5])):
            cust = rng.choices(list(CUSTOMER_WEIGHT), list(CUSTOMER_WEIGHT.values()))[0]
            weights = [SALES_PROFILE[x][0]
                       * (4 if prod[x][2] == CUSTOMER_PREF.get(cust) else 1)
                       * (6 if x in NO_RESTOCK_AFTER and day > NO_RESTOCK_AFTER[x] else 1)
                       for x in pids]
            pid = rng.choices(pids, weights)[0]
            _, lo, hi, bulk = SALES_PROFILE[pid]
            qty = rng.randint(lo, hi)
            if cust in BULK_CUSTOMERS:
                qty *= rng.randint(1, bulk)
            qty = min(qty, stock[pid])              # never sell more than we have
            if qty <= 0:
                continue
            price = round_price(prod[pid][7] * drift)
            if cust in BULK_CUSTOMERS and rng.random() < 0.4:
                price = round_price(price * 0.98)   # small bulk discount
            total = qty * price

            if cust == "WALKIN":
                paid = total
            else:
                r = rng.random()
                if r < 0.40:
                    paid = total
                elif r < 0.75:
                    paid = int(round(total * rng.choice([0.3, 0.5, 0.6]), -2))
                else:
                    paid = 0
                if cust_balance[cust] + (total - paid) > cust_limit[cust]:
                    paid = total                    # credit limit reached: cash only
            ptype = "Cash" if paid >= total else ("Credit" if paid == 0 else "Partial")
            sales.append((f"SAL-{len(sales) + 1:04d}", day, cust, pid, qty, price, paid, ptype))
            stock[pid] -= qty
            cust_balance[cust] += total - paid

        # 3) Customer payments (end of day)
        for cid in cust_balance:
            bal = cust_balance[cid]
            if cid != "WALKIN" and bal >= 1000 and rng.random() < 0.07:
                if rng.random() < 0.35:
                    amount = bal
                else:
                    amount = min(bal, max(100, int(round(bal * rng.uniform(0.3, 0.8), -2))))
                method = rng.choice(["Cash", "Cash", "eSewa", "Khalti", "Bank", "Cheque"])
                remark = "Full settlement" if amount == bal else "Part payment"
                cust_payments.append((f"CPAY-{len(cust_payments) + 1:04d}", day, cid, amount, method, remark))
                cust_balance[cid] -= amount

        # 4) Supplier payments (end of day)
        for sid in sup_balance:
            bal = sup_balance[sid]
            if bal >= 5000 and rng.random() < 0.06:
                if rng.random() < 0.3:
                    amount = bal
                else:
                    amount = min(bal, max(1000, int(round(bal * rng.uniform(0.4, 0.9), -3))))
                method = rng.choice(["Bank", "Bank", "Cheque", "eSewa"])
                remark = "Settlement" if amount == bal else "Part payment"
                sup_payments.append((f"SPAY-{len(sup_payments) + 1:04d}", day, sid, amount, method, remark))
                sup_balance[sid] -= amount

        day += timedelta(days=1)

    return {"purchases": purchases, "sales": sales,
            "customer_payments": cust_payments, "supplier_payments": sup_payments,
            "final_stock": stock, "cust_balance": cust_balance, "sup_balance": sup_balance}


# ----------------------------------------------------------------------------
# Deliberate mistakes (for testing the Phase 4 validator)
# ----------------------------------------------------------------------------
def plant_errors(data: dict) -> list:
    """Append bad rows to the data. Returns a list of text lines describing each one."""
    sales, purchases = data["sales"], data["purchases"]
    notes = []
    d = END_DATE

    def note(sheet, row_id, what, expected):
        notes.append(f"{sheet:<18}| {row_id:<9}| {what:<46}| expected: {expected}")

    # --- Sales ---
    sales.append(("SAL-0010", d, "WALKIN", "P010", 2, 520, 1040, "Cash"))
    note("Sales", "SAL-0010", "Duplicate Sale_ID (already exists)", "ERROR duplicate ID")

    sales.append(("SAL-9001", d, "CUS001", "P018", 25, 5600, 140000, "Cash"))
    note("Sales", "SAL-9001", "Sells 25 drills, far more than in stock", "ERROR oversell")

    sales.append(("SAL-9002", d, "WALKIN", "P019", -3, 260, -780, "Cash"))
    note("Sales", "SAL-9002", "Negative quantity", "ERROR quantity must be > 0")

    sales.append(("SAL-9003", d, "WALKIN", "P999", 1, 100, 100, "Cash"))
    note("Sales", "SAL-9003", "Unknown Product_ID P999", "ERROR unknown product")

    sales.append(("SAL-9004", d, "CUS099", "P014", 5, 130, 650, "Cash"))
    note("Sales", "SAL-9004", "Unknown Customer_ID CUS099", "ERROR unknown customer")

    sales.append(("SAL-9005", d, "WALKIN", "P014", 10, 130, 2000, "Cash"))
    note("Sales", "SAL-9005", "Amount_Paid (2000) greater than total (1300)", "ERROR overpaid")

    sales.append(("SAL-9006", "31-02-2026", "WALKIN", "P019", 1, 260, 260, "Cash"))
    note("Sales", "SAL-9006", "Impossible date typed as text", "ERROR invalid date")

    # Credit-limit warning: pick a well-stocked product not used by the rows above
    skip = {"P010", "P018", "P019", "P014", "P999"}
    prices = {p[0]: p[7] for p in PRODUCTS}
    pid = max((x for x in data["final_stock"] if x not in skip),
              key=lambda x: data["final_stock"][x] * prices[x])
    qty = max(1, int(data["final_stock"][pid] * 0.8))
    price = prices[pid]
    sales.append(("SAL-9007", d, "CUS006", pid, qty, price, 0, "Credit"))
    note("Sales", "SAL-9007", f"{qty} x {pid} on credit; CUS006 limit is 20,000",
         "WARNING credit limit exceeded")

    # --- Purchases ---
    p0 = purchases[4]
    purchases.append((p0[0], d, p0[2], p0[3], 10, p0[5], 0, "INV-9001"))
    note("Purchases", p0[0], "Duplicate Purchase_ID", "ERROR duplicate ID")

    purchases.append(("PUR-9001", d, "SUP001", "P999", 10, 100, 0, "INV-9002"))
    note("Purchases", "PUR-9001", "Unknown Product_ID P999", "ERROR unknown product")

    purchases.append(("PUR-9002", d, "SUP099", "P001", 10, 880, 0, "INV-9003"))
    note("Purchases", "PUR-9002", "Unknown Supplier_ID SUP099", "ERROR unknown supplier")

    purchases.append(("PUR-9003", d, "SUP001", "P001", 0, 880, 0, "INV-9004"))
    note("Purchases", "PUR-9003", "Quantity is zero", "ERROR quantity must be > 0")

    purchases.append(("PUR-9004", d, "SUP001", "P002", 10, 860, 20000, "INV-9005"))
    note("Purchases", "PUR-9004", "Amount_Paid (20000) greater than total (8600)", "ERROR overpaid")

    # --- Customer payments ---
    data["customer_payments"].append(("CPAY-9001", d, "CUS099", 5000, "Cash", "Unknown customer"))
    note("Customer_Payments", "CPAY-9001", "Payment from unknown customer CUS099", "ERROR unknown customer")

    data["customer_payments"].append(("CPAY-9002", d, "CUS002", -1000, "Cash", "Negative amount"))
    note("Customer_Payments", "CPAY-9002", "Negative payment amount", "ERROR amount must be > 0")

    return notes


# ----------------------------------------------------------------------------
# Excel styling helpers
# ----------------------------------------------------------------------------
BLUE_FILL = PatternFill("solid", start_color="1F4E78")    # input column headers
GRAY_FILL = PatternFill("solid", start_color="7F7F7F")    # auto / Python-written headers
AUTO_CELL_FILL = PatternFill("solid", start_color="F2F2F2")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name=FONT, size=10)

MONEY = "#,##0.00"
WHOLE_MONEY = "#,##0"
DATE_FMT = "yyyy-mm-dd"


def write_sheet(ws, columns, rows, tab_color):
    """columns = [(header, width, number_format, kind)] where kind is 'input' or 'auto'.
    rows = list of lists (None = leave cell empty)."""
    ws.sheet_properties.tabColor = tab_color
    for col, (header, width, fmt, kind) in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = HEADER_FONT
        cell.fill = BLUE_FILL if kind == "input" else GRAY_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 30

    for r, row in enumerate(rows, start=2):
        for c, value in enumerate(row, start=1):
            if value is not None:
                ws.cell(row=r, column=c, value=value)

    last = max(len(rows) + 1, 1)
    for r in range(2, last + 1):
        for c, (_, _, fmt, kind) in enumerate(columns, start=1):
            cell = ws.cell(row=r, column=c)
            cell.font = BODY_FONT
            if fmt:
                cell.number_format = fmt
            if kind == "auto":
                cell.fill = AUTO_CELL_FILL
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last}"


def add_list_validation(ws, cell_range, formula, title, message, strict=True):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showErrorMessage=True, errorTitle=title, error=message)
    dv.errorStyle = "stop" if strict else "warning"
    ws.add_data_validation(dv)
    dv.add(cell_range)


def add_number_validation(ws, cell_range, operator, value, title, message):
    dv = DataValidation(type="decimal", operator=operator, formula1=str(value), allow_blank=True,
                        showErrorMessage=True, errorTitle=title, error=message)
    ws.add_data_validation(dv)
    dv.add(cell_range)


def add_date_validation(ws, cell_range):
    dv = DataValidation(type="date", operator="between", formula1="DATE(2020,1,1)",
                        formula2="DATE(2100,12,31)", allow_blank=True, showErrorMessage=True,
                        errorTitle="Invalid date", error="Enter a real date, e.g. 2026-12-01")
    ws.add_data_validation(dv)
    dv.add(cell_range)


def highlight_unknown(ws, cell_range, first_cell):
    red = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
    ws.conditional_formatting.add(
        cell_range, FormulaRule(formula=[f'{first_cell}="Unknown ID"'], fill=red,
                                font=Font(name=FONT, color="9C0006")))


def lookup(id_cell, sheet, name_col):
    return (f'=IF({id_cell}="","",IFERROR(INDEX({sheet}!${name_col}$2:${name_col}${MAX_ROW},'
            f'MATCH({id_cell},{sheet}!$A$2:$A${MAX_ROW},0)),"Unknown ID"))')


# ----------------------------------------------------------------------------
# Workbook builder
# ----------------------------------------------------------------------------
def blank_data() -> dict:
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

    # --- Product_Master ---
    ws = wb.active
    ws.title = S["products"]
    cols = [("Product_ID", 12, None, "input"), ("Product_Name", 36, None, "input"),
            ("Category", 18, None, "input"), ("Brand", 14, None, "input"),
            ("Unit", 9, None, "input"), ("Opening_Stock", 14, "#,##0", "input"),
            ("Opening_Cost", 14, MONEY, "input"), ("Selling_Price", 14, MONEY, "input"),
            ("Reorder_Level", 14, "#,##0", "input"), ("Supplier_ID", 12, None, "input"),
            ("Status", 10, None, "input")]
    write_sheet(ws, cols, [list(p) + ["Active"] for p in products], INPUT_TAB)
    add_list_validation(ws, f"C2:C{MAX_ROW}",
                        '"Cement,Paint,Electrical,Pipes & Fittings,Hardware Tools"',
                        "New category?", "Not in the list. Click Yes to keep it anyway.", strict=False)
    add_list_validation(ws, f"E2:E{MAX_ROW}", '"Bag,Kg,Ltr,Bundle,Coil,Piece,Meter,Box"',
                        "New unit?", "Not in the list. Click Yes to keep it anyway.", strict=False)
    add_list_validation(ws, f"J2:J{MAX_ROW}", f"=Suppliers!$A$2:$A${MAX_ROW}",
                        "Unknown supplier", "Pick a Supplier_ID from the Suppliers sheet.")
    add_list_validation(ws, f"K2:K{MAX_ROW}", '"Active,Inactive"', "Invalid status",
                        "Choose Active or Inactive.")
    add_number_validation(ws, f"F2:F{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid", "Must be 0 or more.")
    add_number_validation(ws, f"G2:H{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid", "Must be 0 or more.")
    add_number_validation(ws, f"I2:I{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid", "Must be 0 or more.")

    # --- Purchases ---
    ws = wb.create_sheet(S["purchases"])
    cols = [("Purchase_ID", 13, None, "input"), ("Date", 12, DATE_FMT, "input"),
            ("Supplier_ID", 12, None, "input"), ("Product_ID", 12, None, "input"),
            ("Quantity", 10, None, "input"), ("Unit_Cost", 12, MONEY, "input"),
            ("Total_Cost", 14, MONEY, "auto"), ("Amount_Paid", 14, MONEY, "input"),
            ("Invoice_No", 12, None, "input"), ("Product_Name", 34, None, "auto"),
            ("Supplier_Name", 30, None, "auto")]
    rows = [[p[0], p[1], p[2], p[3], p[4], p[5], None, p[6], p[7]] for p in data["purchases"]]
    write_sheet(ws, cols, rows, INPUT_TAB)
    for r in range(2, MAX_ROW + 1):
        ws.cell(r, 7, f'=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),E{r}*F{r},"")')
        ws.cell(r, 10, lookup(f"D{r}", S["products"], "B"))
        ws.cell(r, 11, lookup(f"C{r}", S["suppliers"], "B"))
        for c in (7, 10, 11):
            cell = ws.cell(r, c)
            cell.font = BODY_FONT
            cell.fill = AUTO_CELL_FILL
            if c == 7:
                cell.number_format = MONEY
    ws.auto_filter.ref = f"A1:K{MAX_ROW}"
    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Suppliers!$A$2:$A${MAX_ROW}",
                        "Unknown supplier", "Pick a Supplier_ID from the Suppliers sheet.")
    add_list_validation(ws, f"D2:D{MAX_ROW}", f"=Product_Master!$A$2:$A${MAX_ROW}",
                        "Unknown product", "Pick a Product_ID from Product_Master.")
    add_number_validation(ws, f"E2:E{MAX_ROW}", "greaterThan", 0, "Invalid quantity", "Quantity must be above 0.")
    add_number_validation(ws, f"F2:F{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid cost", "Cost cannot be negative.")
    add_number_validation(ws, f"H2:H{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid amount", "Cannot be negative.")
    highlight_unknown(ws, f"J2:K{MAX_ROW}", "J2")

    # --- Sales ---
    ws = wb.create_sheet(S["sales"])
    cols = [("Sale_ID", 13, None, "input"), ("Date", 12, DATE_FMT, "input"),
            ("Customer_ID", 13, None, "input"), ("Product_ID", 12, None, "input"),
            ("Quantity", 10, None, "input"), ("Unit_Price", 12, MONEY, "input"),
            ("Total_Amount", 14, MONEY, "auto"), ("Amount_Paid", 14, MONEY, "input"),
            ("Payment_Type", 13, None, "input"), ("Product_Name", 34, None, "auto"),
            ("Customer_Name", 30, None, "auto")]
    rows = [[s[0], s[1], s[2], s[3], s[4], s[5], None, s[6], s[7]] for s in data["sales"]]
    write_sheet(ws, cols, rows, INPUT_TAB)
    for r in range(2, MAX_ROW + 1):
        ws.cell(r, 7, f'=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),E{r}*F{r},"")')
        ws.cell(r, 10, lookup(f"D{r}", S["products"], "B"))
        ws.cell(r, 11, lookup(f"C{r}", S["customers"], "B"))
        for c in (7, 10, 11):
            cell = ws.cell(r, c)
            cell.font = BODY_FONT
            cell.fill = AUTO_CELL_FILL
            if c == 7:
                cell.number_format = MONEY
    ws.auto_filter.ref = f"A1:K{MAX_ROW}"
    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Customers!$A$2:$A${MAX_ROW}",
                        "Unknown customer", "Pick a Customer_ID (use WALKIN for cash customers).")
    add_list_validation(ws, f"D2:D{MAX_ROW}", f"=Product_Master!$A$2:$A${MAX_ROW}",
                        "Unknown product", "Pick a Product_ID from Product_Master.")
    add_list_validation(ws, f"I2:I{MAX_ROW}", '"Cash,Credit,Partial"', "Invalid type",
                        "Choose Cash, Credit or Partial.")
    add_number_validation(ws, f"E2:E{MAX_ROW}", "greaterThan", 0, "Invalid quantity", "Quantity must be above 0.")
    add_number_validation(ws, f"F2:F{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid price", "Price cannot be negative.")
    add_number_validation(ws, f"H2:H{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid amount", "Cannot be negative.")
    highlight_unknown(ws, f"J2:K{MAX_ROW}", "J2")

    # --- Stock_Summary (Python writes this sheet) ---
    ws = wb.create_sheet(S["stock"])
    cols = [(h, w, f, "auto") for h, w, f in [
        ("Product_ID", 12, None), ("Product_Name", 36, None), ("Category", 18, None),
        ("Unit", 9, None), ("Opening_Stock", 14, "#,##0"), ("Total_In", 12, "#,##0"),
        ("Total_Out", 12, "#,##0"), ("Current_Stock", 14, "#,##0"), ("Avg_Cost", 12, MONEY),
        ("Stock_Value", 16, MONEY), ("Reorder_Level", 14, "#,##0"), ("Status", 10, None)]]
    write_sheet(ws, cols, [], OUTPUT_TAB)
    ws["N1"] = "Written by Python (Phase 5). Do not type here - it is overwritten on every run."
    ws["N1"].font = Font(name=FONT, italic=True, color="7F7F7F")

    # --- Customers ---
    ws = wb.create_sheet(S["customers"])
    cols = [("Customer_ID", 13, None, "input"), ("Customer_Name", 32, None, "input"),
            ("Phone", 13, None, "input"), ("Address", 26, None, "input"),
            ("PAN_No", 12, None, "input"), ("Credit_Limit", 14, WHOLE_MONEY, "input"),
            ("Total_Sales", 14, WHOLE_MONEY, "auto"), ("Total_Paid", 14, WHOLE_MONEY, "auto"),
            ("Balance_Due", 14, WHOLE_MONEY, "auto"), ("Opening_Balance", 16, WHOLE_MONEY, "input")]
    write_sheet(ws, cols, [list(c) for c in customers], INPUT_TAB)
    add_number_validation(ws, f"F2:F{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid", "Must be 0 or more.")
    add_number_validation(ws, f"J2:J{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid",
                          "Opening_Balance = what this customer already owed you on the start day. 0 or more.")

    # --- Customer_Payments ---
    ws = wb.create_sheet(S["customer_payments"])
    cols = [("Payment_ID", 13, None, "input"), ("Date", 12, DATE_FMT, "input"),
            ("Customer_ID", 13, None, "input"), ("Amount", 14, MONEY, "input"),
            ("Method", 12, None, "input"), ("Remarks", 26, None, "input")]
    write_sheet(ws, cols, [list(p) for p in data["customer_payments"]], INPUT_TAB)
    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Customers!$A$2:$A${MAX_ROW}",
                        "Unknown customer", "Pick a Customer_ID from the Customers sheet.")
    add_list_validation(ws, f"E2:E{MAX_ROW}", '"Cash,eSewa,Khalti,Bank,Cheque"', "Invalid method",
                        "Choose Cash, eSewa, Khalti, Bank or Cheque.")
    add_number_validation(ws, f"D2:D{MAX_ROW}", "greaterThan", 0, "Invalid amount", "Amount must be above 0.")

    # --- Suppliers ---
    ws = wb.create_sheet(S["suppliers"])
    cols = [("Supplier_ID", 13, None, "input"), ("Supplier_Name", 32, None, "input"),
            ("Phone", 13, None, "input"), ("Address", 22, None, "input"),
            ("PAN_No", 12, None, "input"), ("Total_Purchased", 16, WHOLE_MONEY, "auto"),
            ("Total_Paid", 14, WHOLE_MONEY, "auto"), ("Balance_Payable", 16, WHOLE_MONEY, "auto"),
            ("Opening_Balance", 16, WHOLE_MONEY, "input")]
    write_sheet(ws, cols, [list(s) for s in suppliers], INPUT_TAB)
    add_number_validation(ws, f"I2:I{MAX_ROW}", "greaterThanOrEqual", 0, "Invalid",
                          "Opening_Balance = what you already owed this supplier on the start day. 0 or more.")

    # --- Supplier_Payments ---
    ws = wb.create_sheet(S["supplier_payments"])
    cols = [("Payment_ID", 13, None, "input"), ("Date", 12, DATE_FMT, "input"),
            ("Supplier_ID", 13, None, "input"), ("Amount", 14, MONEY, "input"),
            ("Method", 12, None, "input"), ("Remarks", 26, None, "input")]
    write_sheet(ws, cols, [list(p) for p in data["supplier_payments"]], INPUT_TAB)
    add_date_validation(ws, f"B2:B{MAX_ROW}")
    format_date_column(ws)
    add_list_validation(ws, f"C2:C{MAX_ROW}", f"=Suppliers!$A$2:$A${MAX_ROW}",
                        "Unknown supplier", "Pick a Supplier_ID from the Suppliers sheet.")
    add_list_validation(ws, f"E2:E{MAX_ROW}", '"Cash,eSewa,Khalti,Bank,Cheque"', "Invalid method",
                        "Choose Cash, eSewa, Khalti, Bank or Cheque.")
    add_number_validation(ws, f"D2:D{MAX_ROW}", "greaterThan", 0, "Invalid amount", "Amount must be above 0.")

    # --- Dashboard (Python writes this sheet in Phase 8) ---
    ws = wb.create_sheet(S["dashboard"])
    ws.sheet_properties.tabColor = OUTPUT_TAB
    ws["A1"] = "=Settings!B2"
    ws["A1"].font = Font(name=FONT, size=18, bold=True, color="1F4E78")
    ws["A2"] = "Smart Stock Management Dashboard"
    ws["A2"].font = Font(name=FONT, size=12, color="7F7F7F")
    ws["A4"] = "This sheet is generated by Python (Phase 8). Run:  python main.py"
    ws["A4"].font = Font(name=FONT, italic=True, color="7F7F7F")
    ws.column_dimensions["A"].width = 60

    # --- Settings ---
    ws = wb.create_sheet(S["settings"])
    ws.sheet_properties.tabColor = INPUT_TAB
    for col, (h, w) in enumerate([("Setting", 24), ("Value", 28), ("Description", 70)], start=1):
        c = ws.cell(row=1, column=col, value=h)
        c.font, c.fill = HEADER_FONT, BLUE_FILL
        c.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(col)].width = w
    for r, (k, v, desc) in enumerate(settings_rows, start=2):
        ws.cell(r, 1, k).font = BODY_FONT
        vc = ws.cell(r, 2, v)
        vc.font = BODY_FONT
        vc.alignment = Alignment(horizontal="left")
        if isinstance(v, date):
            vc.number_format = DATE_FMT
        ws.cell(r, 3, desc).font = BODY_FONT
    add_list_validation(ws, "B7", '"Yes,No"', "Invalid", "Choose Yes or No.")

    ws["E1"], ws["E1"].font, ws["E1"].fill = "HOW TO USE THIS WORKBOOK", HEADER_FONT, BLUE_FILL
    ws.column_dimensions["E"].width = 78
    if blank:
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
    for i, line in enumerate(legend, start=2):
        ws.cell(i, 5, line).font = BODY_FONT

    return wb


# ----------------------------------------------------------------------------
# Command line
# ----------------------------------------------------------------------------
def main() -> None:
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


if __name__ == "__main__":
    main()