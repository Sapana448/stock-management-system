"""Writes results back into the Excel workbook.

Output sheets written by Python (the owner never types in them):
  * Errors         (Phase 4)  every rejected row and warning
  * Stock_Summary  (Phase 5)  current stock, average cost, stock value, LOW / OUT status
Later phases add the customer / supplier balances and the Dashboard here.

write_results() loads the workbook ONCE, fills every output sheet, and saves ONCE.
"""
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from src import config
from src.logger_setup import get_logger

log = get_logger(__name__)

FONT = "Arial"
RED_HEADER = PatternFill("solid", start_color="C00000")
GRAY_HEADER = PatternFill("solid", start_color="7F7F7F")
ERROR_FILL = PatternFill("solid", start_color="FFC7CE")
WARNING_FILL = PatternFill("solid", start_color="FFEB9C")
OK_FILL = PatternFill("solid", start_color="C6EFCE")

# (column name, width, number format)
STOCK_LAYOUT = [
    ("Product_ID", 12, None), ("Product_Name", 36, None), ("Category", 18, None),
    ("Unit", 9, None), ("Opening_Stock", 14, "General"), ("Total_In", 12, "General"),
    ("Total_Out", 12, "General"), ("Current_Stock", 14, "General"), ("Avg_Cost", 12, "#,##0.00"),
    ("Stock_Value", 16, "#,##0.00"), ("Reorder_Level", 14, "General"), ("Status", 10, None),
]
STATUS_STYLE = {   # fill colour, font colour
    "OUT": (PatternFill("solid", start_color="FFC7CE"), "9C0006"),
    "LOW": (PatternFill("solid", start_color="FFEB9C"), "9C5700"),
    "OK": (PatternFill("solid", start_color="C6EFCE"), "006100"),
}


def _fresh_sheet(wb, name: str, tab_color: str):
    """Delete the sheet if it exists and create it again in the SAME position."""
    position = wb.sheetnames.index(name) if name in wb.sheetnames else len(wb.sheetnames)
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, position)
    ws.sheet_properties.tabColor = tab_color
    return ws


def _header(ws, headers, widths, fill):
    for col, (header, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 30


# ----------------------------------------------------------------------------
# Errors sheet (Phase 4)
# ----------------------------------------------------------------------------
def _fill_errors(wb, issues: pd.DataFrame) -> None:
    ws = _fresh_sheet(wb, config.ERRORS_SHEET, "C00000")
    headers = ["Severity", "Sheet", "Excel_Row", "Record_ID", "Rule", "Message"]
    _header(ws, headers, [11, 20, 11, 14, 24, 95], RED_HEADER)

    if issues.empty:
        ws.cell(row=2, column=1, value="OK").fill = OK_FILL
        ws.cell(row=2, column=6, value="No problems found in the last check.")
        rows_written = 1
    else:
        for r, rec in enumerate(issues.to_dict("records"), start=2):
            for c, header in enumerate(headers, start=1):
                ws.cell(row=r, column=c, value=rec[header])
            ws.cell(row=r, column=1).fill = ERROR_FILL if rec["Severity"] == "ERROR" else WARNING_FILL
        rows_written = len(issues)

    for row in ws.iter_rows(min_row=2, max_row=rows_written + 1):
        for cell in row:
            cell.font = Font(name=FONT, size=10)

    ws["H1"] = f"Last checked: {datetime.now():%Y-%m-%d %H:%M:%S}"
    ws["H1"].font = Font(name=FONT, italic=True, color="7F7F7F")
    ws.column_dimensions["H"].width = 30
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{rows_written + 1}"


# ----------------------------------------------------------------------------
# Stock_Summary sheet (Phase 5)
# ----------------------------------------------------------------------------
def _fill_stock(wb, stock: pd.DataFrame) -> None:
    ws = _fresh_sheet(wb, config.SHEETS["stock"], "7F7F7F")
    headers = [name for name, _, _ in STOCK_LAYOUT]
    _header(ws, headers, [w for _, w, _ in STOCK_LAYOUT], GRAY_HEADER)

    for r, rec in enumerate(stock.to_dict("records"), start=2):
        for c, (name, _, fmt) in enumerate(STOCK_LAYOUT, start=1):
            cell = ws.cell(row=r, column=c, value=rec[name])
            cell.font = Font(name=FONT, size=10)
            if fmt:
                cell.number_format = fmt
        fill, font_color = STATUS_STYLE[rec["Status"]]
        status_cell = ws.cell(row=r, column=len(STOCK_LAYOUT))
        status_cell.fill = fill
        status_cell.font = Font(name=FONT, size=10, bold=True, color=font_color)
        status_cell.alignment = Alignment(horizontal="center")

    last = len(stock) + 1
    if stock.empty:
        ws.cell(row=2, column=1, value="No products yet. Add them in Product_Master, then run again.").font = \
            Font(name=FONT, italic=True, color="7F7F7F")
    else:
        total_row = last + 1
        ws.cell(row=total_row, column=1, value="TOTAL STOCK VALUE").font = Font(name=FONT, bold=True, size=10)
        value_col = [n for n, _, _ in STOCK_LAYOUT].index("Stock_Value") + 1
        letter = get_column_letter(value_col)
        total = ws.cell(row=total_row, column=value_col, value=f"=SUM({letter}2:{letter}{last})")
        total.font = Font(name=FONT, bold=True, size=10)
        total.number_format = "#,##0.00"

    ws["N1"] = "Written by Python on every run. Do not type here - your changes would be overwritten."
    ws["N1"].font = Font(name=FONT, italic=True, color="7F7F7F")
    ws["N2"] = f"Last updated: {datetime.now():%Y-%m-%d %H:%M:%S}"
    ws["N2"].font = Font(name=FONT, italic=True, color="7F7F7F")
    ws.column_dimensions["N"].width = 70
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(STOCK_LAYOUT))}{last}"

# ----------------------------------------------------------------------------
# Customers / Suppliers gray columns (Phase 7)
# ----------------------------------------------------------------------------
AUTO_FILL = PatternFill("solid", start_color="F2F2F2")
OVER_LIMIT_FILL = PatternFill("solid", start_color="FFC7CE")
OVERDUE_FILL = PatternFill("solid", start_color="FFEB9C")


def _fill_party_sheet(wb, sheet_name: str, id_header: str, columns: list, balance_header: str,
                      table: pd.DataFrame, id_column: str) -> None:
    """Write the gray (automatic) columns of the Customers / Suppliers sheet.
    `columns` = [(Excel header, table column)]. The columns the owner types are never touched."""
    if sheet_name not in wb.sheetnames:
        log.warning("Sheet '%s' not found - balances were not written there.", sheet_name)
        return
    ws = wb[sheet_name]
    headers = {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}
    wanted = [id_header] + [h for h, _ in columns]
    absent = [h for h in wanted if h not in headers]
    if absent:
        log.warning("Sheet '%s' is missing column(s) %s - balances were not written there.", sheet_name, absent)
        return

    by_id = table.set_index(id_column)
    for r in range(2, ws.max_row + 1):
        raw_id = ws.cell(row=r, column=headers[id_header]).value
        if raw_id is None or str(raw_id).strip() == "":
            continue
        pid = str(raw_id).strip()
        known = pid in by_id.index
        for header, source in columns:
            cell = ws.cell(row=r, column=headers[header])
            cell.value = round(float(by_id.at[pid, source]), 2) if known else None
            cell.number_format = "#,##0.00"
            cell.font = Font(name=FONT, size=10)
            cell.fill = AUTO_FILL
        if known:                                   # colour the balance cell
            status = str(by_id.at[pid, "Status"])
            balance_cell = ws.cell(row=r, column=headers[balance_header])
            if "OVER LIMIT" in status:
                balance_cell.fill, balance_cell.font = OVER_LIMIT_FILL, Font(name=FONT, size=10, bold=True, color="9C0006")
            elif "OVERDUE" in status:
                balance_cell.fill, balance_cell.font = OVERDUE_FILL, Font(name=FONT, size=10, bold=True, color="9C5700")


def _fill_balances(wb, customers: pd.DataFrame, suppliers: pd.DataFrame) -> None:
    _fill_party_sheet(wb, config.SHEETS["customers"], "Customer_ID",
                      [("Total_Sales", "Total_Sales"), ("Total_Paid", "Total_Paid"), ("Balance_Due", "Balance_Due")],
                      "Balance_Due", customers, "Customer_ID")
    _fill_party_sheet(wb, config.SHEETS["suppliers"], "Supplier_ID",
                      [("Total_Purchased", "Total_Purchased"), ("Total_Paid", "Total_Paid"),
                       ("Balance_Payable", "Balance_Payable")],
                      "Balance_Payable", suppliers, "Supplier_ID")
# ----------------------------------------------------------------------------
# Public functions
# ----------------------------------------------------------------------------
def write_errors_sheet(workbook_path: Path, issues: pd.DataFrame) -> None:
    """Create (or replace) only the 'Errors' sheet."""
    wb = load_workbook(workbook_path)                 # formulas and dropdowns are kept
    _fill_errors(wb, issues)
    wb.save(workbook_path)
    log.info("Errors sheet updated (%d issue%s)", len(issues), "" if len(issues) == 1 else "s")


def write_stock_summary(workbook_path: Path, stock: pd.DataFrame) -> None:
    """Create (or replace) only the 'Stock_Summary' sheet."""
    wb = load_workbook(workbook_path)
    _fill_stock(wb, stock)
    wb.save(workbook_path)
    log.info("Stock_Summary sheet updated (%d products)", len(stock))


def write_results(workbook_path: Path, issues: pd.DataFrame, stock: pd.DataFrame,
                  customers: pd.DataFrame = None, suppliers: pd.DataFrame = None, dashboard=None) -> None:
    """Fill every output sheet, loading and saving the workbook only once.
    customers / suppliers (optional) = the balance tables from balances.py.
    dashboard (optional) = a DashboardData object from dashboard.py.
    Raises PermissionError if the workbook is open in Excel."""
    wb = load_workbook(workbook_path)
    _fill_errors(wb, issues)
    _fill_stock(wb, stock)
    if customers is not None and suppliers is not None:
        _fill_balances(wb, customers, suppliers)
    if dashboard is not None:
        dashboard.fill(wb)
    wb.save(workbook_path)
    log.info("Workbook updated: Errors (%d issues), Stock_Summary (%d products)%s", len(issues), len(stock),
             ", customer and supplier balances" if customers is not None else "")