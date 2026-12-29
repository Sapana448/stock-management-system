"""Daily, weekly and monthly sales reports, saved as Excel files in the reports/ folder.

One run creates three files (and overwrites the same files when run again for the same period):
    daily_2026-12-10.xlsx
    weekly_2026-12-06_to_2026-12-12.xlsx       (week starts on the Week_Start_Day setting)
    monthly_2026-12.xlsx

Each file has the sheets: Summary, By_Product, By_Customer, Daily_Trend (weekly / monthly only),
Sales_Detail. Everything is built from the ACCEPTED rows only, and profit comes from the
calculator (moving weighted-average cost), so the reports always agree with Stock_Summary.
"""
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from src import config
from src.logger_setup import get_logger

log = get_logger(__name__)

TOL = 0.005
FONT = "Arial"
DAY_INDEX = {"monday": 0, "tuesday": 1, "wednesday": 2, "thursday": 3,
             "friday": 4, "saturday": 5, "sunday": 6}

HEADER_FILL = PatternFill("solid", start_color="1F4E78")
SECTION_FILL = PatternFill("solid", start_color="DDEBF7")

# Measure name shown in Excel, key in the kpis dictionary, kind of number
KPI_ROWS = [
    ("Number of sales", "Transactions", "int"),
    ("Total sales", "Total_Sales", "money"),
    ("Cost of goods sold", "Cost_Of_Goods", "money"),
    ("Estimated gross profit", "Gross_Profit", "money"),
    ("Gross margin", "Margin_Pct", "pct"),
    ("Average sale", "Average_Sale", "money"),
    ("Paid at the time of sale", "Paid_At_Sale", "money"),
    ("Credit given (still unpaid)", "Credit_Given", "money"),
    ("Old credit collected (customer payments)", "Credit_Collected", "money"),
    ("Total money received", "Money_In", "money"),
]

MONEY_COLUMNS = {"Sales", "Cost_Of_Goods", "Gross_Profit", "Paid", "Due", "Total_Amount",
                 "Amount_Paid", "Amount_Due", "Unit_Price"}
PCT_COLUMNS = {"Margin_Pct", "Share_Pct"}

# FIX: columns that must be numeric even when the table is empty
NUMERIC_SALES_COLUMNS = ["Quantity", "Unit_Price", "Total_Amount", "Amount_Paid",
                         "Cost_Of_Goods", "Gross_Profit"]


# ----------------------------------------------------------------------------
# Period helpers
# ----------------------------------------------------------------------------
def week_bounds(anchor, week_start_day: str = "Sunday"):
    """First and last day of the week that contains `anchor`."""
    start_index = DAY_INDEX.get(str(week_start_day).strip().lower(), 6)
    anchor = pd.Timestamp(anchor).normalize()
    start = anchor - pd.Timedelta(days=(anchor.weekday() - start_index) % 7)
    return start, start + pd.Timedelta(days=6)


def month_bounds(anchor):
    """First and last day of the calendar month that contains `anchor`."""
    start = pd.Timestamp(anchor).normalize().replace(day=1)
    return start, start + pd.offsets.MonthEnd(0)


# ----------------------------------------------------------------------------
# Building the numbers
# ----------------------------------------------------------------------------
@dataclass
class SalesReport:
    kind: str                       # "daily", "weekly" or "monthly"
    title: str
    start: pd.Timestamp
    end: pd.Timestamp
    kpis: dict
    previous: dict                  # KPIs of the previous period (for the Change % column)
    previous_label: str
    tables: dict = field(default_factory=dict)

    @property
    def filename(self) -> str:
        if self.kind == "daily":
            return f"daily_{self.start:%Y-%m-%d}.xlsx"
        if self.kind == "weekly":
            return f"weekly_{self.start:%Y-%m-%d}_to_{self.end:%Y-%m-%d}.xlsx"
        return f"monthly_{self.start:%Y-%m}.xlsx"


def prepare_sales(calc, clean: dict) -> pd.DataFrame:
    """Calculator's profit table + how much was paid + customer names."""
    sales = calc.sales_profit.copy()
    paid = clean["sales"][["Sale_ID", "Amount_Paid"]]
    names = clean["customers"][["Customer_ID", "Customer_Name"]]
    sales = sales.merge(paid, on="Sale_ID", how="left").merge(names, on="Customer_ID", how="left")

    # FIX: an empty table has "object" columns; force real dates and real numbers
    sales["Date"] = pd.to_datetime(sales["Date"], errors="coerce")
    for col in NUMERIC_SALES_COLUMNS:
        if col in sales.columns:
            sales[col] = pd.to_numeric(sales[col], errors="coerce").fillna(0)

    sales["Amount_Due"] = (sales["Total_Amount"] - sales["Amount_Paid"]).clip(lower=0).round(2)
    # Payment type comes from the AMOUNTS (not from what was typed), so reports are always consistent
    sales["Payment_Type"] = np.select([sales["Amount_Due"] <= TOL, sales["Amount_Paid"] <= TOL],
                                      ["Cash", "Credit"], default="Partial")
    return sales


def prepare_payments(payments: pd.DataFrame) -> pd.DataFrame:
    """FIX: same protection for the customer payments table (works when it is empty)."""
    payments = payments.copy()
    if "Date" in payments.columns:
        payments["Date"] = pd.to_datetime(payments["Date"], errors="coerce")
    if "Amount" in payments.columns:
        payments["Amount"] = pd.to_numeric(payments["Amount"], errors="coerce").fillna(0)
    return payments


def _between(df: pd.DataFrame, start, end) -> pd.DataFrame:
    return df[(df["Date"] >= start) & (df["Date"] <= end)]


def _kpis(sales: pd.DataFrame, payments: pd.DataFrame) -> dict:
    count = len(sales)
    total = float(sales["Total_Amount"].sum())
    cogs = float(sales["Cost_Of_Goods"].sum())
    profit = total - cogs
    paid = float(sales["Amount_Paid"].sum())
    collected = float(payments["Amount"].sum()) if len(payments) else 0.0
    return {
        "Transactions": count,
        "Total_Sales": round(total, 2),
        "Cost_Of_Goods": round(cogs, 2),
        "Gross_Profit": round(profit, 2),
        "Margin_Pct": round(profit / total * 100, 2) if total > 0 else 0.0,
        "Average_Sale": round(total / count, 2) if count else 0.0,
        "Paid_At_Sale": round(paid, 2),
        "Credit_Given": round(float(sales["Amount_Due"].sum()), 2),
        "Credit_Collected": round(collected, 2),
        "Money_In": round(paid + collected, 2),
    }


def _tables(sales: pd.DataFrame, start, end, with_trend: bool) -> dict:
    total_sales = float(sales["Total_Amount"].sum())

    by_payment = (sales.groupby("Payment_Type")
                  .agg(Transactions=("Sale_ID", "count"), Sales=("Total_Amount", "sum"),
                       Paid=("Amount_Paid", "sum"), Due=("Amount_Due", "sum"))
                  .reindex(["Cash", "Partial", "Credit"]).fillna(0.0))
    by_payment["Transactions"] = by_payment["Transactions"].astype(int)
    by_payment = by_payment.reset_index()

    by_category = (sales.groupby("Category")
                   .agg(Transactions=("Sale_ID", "count"), Sales=("Total_Amount", "sum"),
                        Cost_Of_Goods=("Cost_Of_Goods", "sum"), Gross_Profit=("Gross_Profit", "sum"))
                   .reset_index())
    by_category["Margin_Pct"] = (by_category["Gross_Profit"] / by_category["Sales"] * 100).where(by_category["Sales"] > 0, 0.0)
    by_category["Share_Pct"] = by_category["Sales"] / total_sales * 100 if total_sales > 0 else 0.0
    by_category = by_category.sort_values("Sales", ascending=False).reset_index(drop=True)

    by_product = (sales.groupby(["Product_ID", "Product_Name", "Category"])
                  .agg(Qty_Sold=("Quantity", "sum"), Sales=("Total_Amount", "sum"),
                       Cost_Of_Goods=("Cost_Of_Goods", "sum"), Gross_Profit=("Gross_Profit", "sum"))
                  .reset_index())
    by_product["Margin_Pct"] = (by_product["Gross_Profit"] / by_product["Sales"] * 100).where(by_product["Sales"] > 0, 0.0)
    by_product = by_product.sort_values("Sales", ascending=False).reset_index(drop=True)

    by_customer = (sales.groupby(["Customer_ID", "Customer_Name"], dropna=False)
                   .agg(Transactions=("Sale_ID", "count"), Sales=("Total_Amount", "sum"),
                        Paid=("Amount_Paid", "sum"), Due=("Amount_Due", "sum"))
                   .reset_index().sort_values("Sales", ascending=False).reset_index(drop=True))

    detail = sales.sort_values(["Date", "Sale_ID"])[
        ["Date", "Sale_ID", "Customer_Name", "Product_Name", "Quantity", "Unit_Price", "Total_Amount",
         "Amount_Paid", "Amount_Due", "Cost_Of_Goods", "Gross_Profit"]].reset_index(drop=True)

    tables = {"by_payment": by_payment, "by_category": by_category, "by_product": by_product,
              "by_customer": by_customer, "detail": detail}

    if with_trend:                                   # one row for EVERY day, even days with no sales
        daily = (sales.groupby("Date")
                 .agg(Transactions=("Sale_ID", "count"), Sales=("Total_Amount", "sum"),
                      Gross_Profit=("Gross_Profit", "sum")))
        daily = daily.reindex(pd.date_range(start, end), fill_value=0)
        daily["Transactions"] = daily["Transactions"].astype(int)
        daily.index.name = "Date"
        daily = daily.reset_index()
        daily.insert(1, "Weekday", daily["Date"].dt.strftime("%A"))
        tables["daily_trend"] = daily
    return {name: _round_numbers(df) for name, df in tables.items()}


def _round_numbers(df: pd.DataFrame) -> pd.DataFrame:
    """Round decimal columns to 2 places (leaves dates and text alone)."""
    df = df.copy()
    for col in df.columns:
        if pd.api.types.is_float_dtype(df[col]):
            df[col] = df[col].round(2)
    return df


def build_report(kind: str, start, end, sales: pd.DataFrame, payments: pd.DataFrame,
                 prev_start, prev_end, previous_label: str, title: str) -> SalesReport:
    kpis = _kpis(_between(sales, start, end), _between(payments, start, end))
    previous = _kpis(_between(sales, prev_start, prev_end), _between(payments, prev_start, prev_end))
    tables = _tables(_between(sales, start, end), start, end, with_trend=(kind != "daily"))
    return SalesReport(kind=kind, title=title, start=start, end=end, kpis=kpis,
                       previous=previous, previous_label=previous_label, tables=tables)


def build_all(calc, clean: dict, settings: dict, anchor=None) -> list:
    """Daily, weekly and monthly reports around the `anchor` date.
    Default anchor = the most recent day that has a sale."""
    sales = prepare_sales(calc, clean)
    payments = prepare_payments(clean["customer_payments"])      # FIX
    if anchor is None:
        anchor = sales["Date"].max() if len(sales) else pd.Timestamp.today()
    day = pd.Timestamp(anchor).normalize()
    one, week = pd.Timedelta(days=1), pd.Timedelta(days=7)

    w_start, w_end = week_bounds(day, settings.get("Week_Start_Day", "Sunday"))
    m_start, m_end = month_bounds(day)
    pm_start, pm_end = month_bounds(m_start - one)

    return [
        build_report("daily", day, day, sales, payments, day - one, day - one,
                     f"Previous day ({day - one:%Y-%m-%d})",
                     f"Daily Sales Report - {day:%A %Y-%m-%d}"),
        build_report("weekly", w_start, w_end, sales, payments, w_start - week, w_end - week,
                     "Previous week",
                     f"Weekly Sales Report - {w_start:%Y-%m-%d} to {w_end:%Y-%m-%d}"),
        build_report("monthly", m_start, m_end, sales, payments, pm_start, pm_end,
                     f"Previous month ({pm_start:%B %Y})",
                     f"Monthly Sales Report - {m_start:%B %Y}"),
    ]


# ----------------------------------------------------------------------------
# Writing the Excel files
# ----------------------------------------------------------------------------
def _fmt_for(column: str):
    if column in MONEY_COLUMNS:
        return "#,##0.00"
    if column in PCT_COLUMNS:
        return '0.0"%"'
    if column == "Date":
        return "yyyy-mm-dd"
    if column in ("Quantity", "Qty_Sold"):
        return "General"
    return None


def _write_table(ws, df: pd.DataFrame, row: int, title: str = None) -> int:
    """Writes a titled table starting at `row`. Returns the next free row."""
    if title:
        cell = ws.cell(row=row, column=1, value=title)
        cell.font = Font(name=FONT, bold=True, size=11)
        for c in range(1, max(len(df.columns), 4) + 1):
            ws.cell(row=row, column=c).fill = SECTION_FILL
        row += 1
    for c, name in enumerate(df.columns, start=1):
        cell = ws.cell(row=row, column=c, value=name)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    row += 1
    if df.empty:
        ws.cell(row=row, column=1, value="No sales in this period").font = Font(name=FONT, italic=True, color="7F7F7F")
        return row + 2
    for rec in df.itertuples(index=False):
        for c, (name, value) in enumerate(zip(df.columns, rec), start=1):
            if isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()
            elif isinstance(value, (np.integer,)):
                value = int(value)
            elif isinstance(value, (np.floating,)):
                value = float(value)
            elif not isinstance(value, str) and pd.isna(value):
                value = None
            cell = ws.cell(row=row, column=c, value=value)
            cell.font = Font(name=FONT, size=10)
            fmt = _fmt_for(name)
            if fmt:
                cell.number_format = fmt
        row += 1
    return row + 1


def _autowidth(ws, minimum=12, maximum=46):
    widths = {}
    for r in ws.iter_rows():
        for cell in r:
            if cell.value is not None and not (cell.row <= 3 and cell.column == 1):
                widths[cell.column] = max(widths.get(cell.column, 0), len(str(cell.value)))
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(minimum, min(width + 2, maximum))


def _change(current: float, previous: float):
    return round((current - previous) / previous * 100, 1) if previous > 0 else "n/a"


def _kpi_block(ws, report: SalesReport, row: int) -> int:
    headers = ["Measure", "This period", report.previous_label, "Change %"]
    for c, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=c, value=text)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    row += 1
    for label, key, kind in KPI_ROWS:
        cur, prev = report.kpis[key], report.previous[key]
        fmt = {"int": "#,##0", "money": "#,##0.00", "pct": '0.0"%"'}[kind]
        ws.cell(row=row, column=1, value=label).font = Font(name=FONT, size=10, bold=(key == "Gross_Profit"))
        for col, value in ((2, cur), (3, prev)):
            cell = ws.cell(row=row, column=col, value=value)
            cell.number_format = fmt
            cell.font = Font(name=FONT, size=10, bold=(key == "Gross_Profit"))
        change = ws.cell(row=row, column=4, value=None if kind == "pct" else _change(cur, prev))
        change.number_format = '0.0"%"'
        change.alignment = Alignment(horizontal="right")
        change.font = Font(name=FONT, size=10)
        row += 1
    return row + 1


def _save(wb: Workbook, path: Path) -> None:
    wb.save(path)


def write_report(report: SalesReport, settings: dict, out_dir: Path) -> Path:
    """Create the Excel file for one report. Raises PermissionError if the file is open in Excel."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = settings.get("Shop_Name", "")
    ws["A1"].font = Font(name=FONT, bold=True, size=16, color="1F4E78")
    ws["A2"] = report.title
    ws["A2"].font = Font(name=FONT, bold=True, size=12)
    period = f"{report.start:%Y-%m-%d}" if report.kind == "daily" else f"{report.start:%Y-%m-%d} to {report.end:%Y-%m-%d}"
    ws["A3"] = f"Period: {period}   |   Currency: {settings.get('Currency', '')} (excluding VAT)"
    ws["A3"].font = Font(name=FONT, italic=True, color="7F7F7F")

    row = _kpi_block(ws, report, 5)
    row = _write_table(ws, report.tables["by_payment"], row, "Sales by payment type")
    _write_table(ws, report.tables["by_category"], row, "Sales by category")
    _autowidth(ws)
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["C"].width = 26

    def add_sheet(name, df):
        sheet = wb.create_sheet(name)
        _write_table(sheet, df, 1)
        sheet.freeze_panes = "A2"
        if not df.empty:
            sheet.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{len(df) + 1}"
        _autowidth(sheet)

    add_sheet("By_Product", report.tables["by_product"])
    add_sheet("By_Customer", report.tables["by_customer"])
    if "daily_trend" in report.tables:
        add_sheet("Daily_Trend", report.tables["daily_trend"])
    add_sheet("Sales_Detail", report.tables["detail"])

    path = Path(out_dir) / report.filename
    _save(wb, path)
    return path


@dataclass
class ReportRun:
    reports: list
    files: list
    failed: list


def generate_reports(calc, clean: dict, settings: dict, anchor=None, out_dir=None) -> ReportRun:
    """Build and save the daily, weekly and monthly reports. A locked file is logged, not fatal."""
    out_dir = Path(out_dir) if out_dir else config.REPORT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)
    reports = build_all(calc, clean, settings, anchor)

    files, failed = [], []
    for report in reports:
        try:
            path = write_report(report, settings, out_dir)
            files.append(path)
            log.info("Report saved: %s", path.name)
        except PermissionError:
            failed.append(out_dir / report.filename)
            log.error("Could not save %s - close it in Excel and run again.", report.filename)
    return ReportRun(reports=reports, files=files, failed=failed)