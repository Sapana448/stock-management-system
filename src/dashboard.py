"""The Dashboard sheet: KPI cards, alert tables and the charts, on one printable page.

build_dashboard() collects the numbers (reusing the reports, calculator and balances results,
so the dashboard can never disagree with them). DashboardData.fill(workbook) draws the sheet.
"""
from dataclasses import dataclass, field
from datetime import datetime

import pandas as pd
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

from src import config
from src.excel_writer import _fresh_sheet
from src.logger_setup import get_logger

log = get_logger(__name__)

FONT = "Arial"
COLUMNS = 12                                  # the sheet is a 12-column grid
CARD_COLORS = {                               # background, number colour
    "normal": ("EAF1FA", "1F4E78"),
    "green": ("E3F4E8", "1E7B3F"),
    "amber": ("FFF4D6", "9C5700"),
    "red": ("FDE2E2", "9C0006"),
}
# checked in this order: "OVER LIMIT + OVERDUE" must be red, so OVER LIMIT comes before OVERDUE
STATUS_COLORS = {"OUT": ("FFC7CE", "9C0006"), "LOW": ("FFEB9C", "9C5700"),
                 "OVER LIMIT": ("FFC7CE", "9C0006"), "OVERDUE": ("FFEB9C", "9C5700")}
CHART_SLOTS = [("monthly", "A33"), ("daily30", "G33"), ("category", "A48"),
               ("products", "G48"), ("stock_status", "A63"), ("ageing", "G63")]
IMAGE_SIZE = (570, 285)                       # pixels; 6 columns of width 13 are about 576 px


@dataclass
class DashboardData:
    shop: str
    currency: str
    as_of: pd.Timestamp
    cards: list                               # dicts: label, value, sub, level
    low_stock: pd.DataFrame
    debtors: pd.DataFrame
    products: pd.DataFrame
    suppliers: pd.DataFrame
    images: dict = field(default_factory=dict)  # chart key -> PNG path

    def fill(self, wb) -> None:
        """Replace the Dashboard sheet (same position in the workbook) with a fresh one."""
        ws = _fresh_sheet(wb, config.SHEETS["dashboard"], "1F4E78")
        ws.sheet_view.showGridLines = False
        for col in range(1, COLUMNS + 1):
            ws.column_dimensions[get_column_letter(col)].width = 13

        self._header(ws)
        self._cards(ws)
        self._tables(ws)
        self._charts(ws)

        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.print_area = "A1:L78"
        ws.row_breaks.append(Break(id=31))            # page 1: cards and tables
        ws.row_breaks.append(Break(id=62))            # page 2: four charts, page 3: two charts

    # --- title -------------------------------------------------------------------------
    def _header(self, ws) -> None:
        ws.merge_cells("A1:L1")
        ws["A1"] = self.shop
        ws["A1"].font = Font(name=FONT, size=20, bold=True, color="1F4E78")
        ws.merge_cells("A2:L2")
        ws["A2"] = "Smart Stock Management Dashboard"
        ws["A2"].font = Font(name=FONT, size=12, color="7F7F7F")
        ws.merge_cells("A3:L3")
        ws["A3"] = (f"As at {self.as_of:%A %d %B %Y}   |   Prepared {datetime.now():%Y-%m-%d %H:%M}   |   "
                    f"Amounts in {self.currency}, excluding VAT")
        ws["A3"].font = Font(name=FONT, size=9, italic=True, color="7F7F7F")
        ws.row_dimensions[1].height = 30

    # --- KPI cards ---------------------------------------------------------------------
    def _cards(self, ws) -> None:
        thin = Side(style="thin", color="BFBFBF")
        for i, card in enumerate(self.cards):
            top = 5 if i < 4 else 9
            left = 1 + (i % 4) * 3
            background, number_color = CARD_COLORS[card["level"]]
            fill = PatternFill("solid", start_color=background)
            specs = [(top, card["label"], Font(name=FONT, size=9, bold=True, color="595959"), 18),
                     (top + 1, card["value"], Font(name=FONT, size=18, bold=True, color=number_color), 34),
                     (top + 2, card["sub"], Font(name=FONT, size=9, color="595959"), 18)]
            for row, text, font, height in specs:
                ws.merge_cells(start_row=row, start_column=left, end_row=row, end_column=left + 2)
                cell = ws.cell(row=row, column=left, value=text)
                cell.font = font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws.row_dimensions[row].height = height
                for c in range(left, left + 3):
                    box = ws.cell(row=row, column=c)
                    box.fill = fill
                    box.border = Border(left=thin if c == left else None, right=thin if c == left + 2 else None,
                                        top=thin if row == top else None, bottom=thin if row == top + 2 else None)
        ws.row_dimensions[8].height = 8

    # --- the four small tables ---------------------------------------------------------
    def _tables(self, ws) -> None:
        low = self.low_stock
        shown = low.head(8)
        rows = [[r.Product_Name, f"{r.Current_Stock:g} {r.Unit}", r.Reorder_Level, r.Status] for r in shown.itertuples()]
        if len(low) > 8:
            rows[-1] = [f"+ {len(low) - 7} more items (see Stock_Summary)", "", "", ""]
        _table(ws, 13, 1, "Low-stock items (reorder these)", ["Product", "In stock", "Reorder at", "Status"],
               rows, 8, "All products are above their reorder level.", [None, None, "#,##0", "status"])

        rows = [[r.Customer_Name, r.Balance_Due, r.Days_Outstanding, r.Status] for r in self.debtors.itertuples()]
        _table(ws, 13, 7, "Chase first: customers who owe (oldest bill first)",
               ["Customer", "Owes", "Days", "Status"], rows, 8, "Nobody owes you anything.",
               [None, "#,##0", "0", "status"])

        rows = [[r.Product_Name, r.Sales, r.Gross_Profit, r.Margin_Pct] for r in self.products.itertuples()]
        _table(ws, 24, 1, "Top 5 products this month", ["Product", "Sales", "Profit", "Margin %"], rows, 5,
               "No sales this month.", [None, "#,##0", "#,##0", '0.0"%"'])

        rows = [[r.Supplier_Name, r.Balance_Payable, r.Days_Outstanding, r.Status] for r in self.suppliers.itertuples()]
        _table(ws, 24, 7, "Suppliers you need to pay", ["Supplier", "You owe", "Days", "Status"], rows, 5,
               "You owe no supplier anything.", [None, "#,##0", "0", "status"])

    # --- charts ------------------------------------------------------------------------
    def _charts(self, ws) -> None:
        ws.merge_cells("A32:L32")
        ws["A32"] = "Charts"
        ws["A32"].font = Font(name=FONT, size=12, bold=True, color="FFFFFF")
        ws["A32"].fill = PatternFill("solid", start_color="1F4E78")
        for key, anchor in CHART_SLOTS:
            path = self.images.get(key)
            if path is None:
                ws[anchor] = f"Chart '{key}' could not be drawn (see logs/app.log)"
                ws[anchor].font = Font(name=FONT, italic=True, color="9C0006")
                continue
            image = XLImage(str(path))
            image.width, image.height = IMAGE_SIZE
            ws.add_image(image, anchor)


def _table(ws, top, left, title, headers, rows, max_rows, empty_text, formats) -> None:
    """A small table: the first column is 3 grid columns wide (long names), the others 1 each."""
    end = left + 5
    ws.merge_cells(start_row=top, start_column=left, end_row=top, end_column=end)
    title_cell = ws.cell(row=top, column=left, value=title)
    title_cell.font = Font(name=FONT, size=11, bold=True, color="FFFFFF")
    for c in range(left, end + 1):
        ws.cell(row=top, column=c).fill = PatternFill("solid", start_color="1F4E78")

    positions = [(left, left + 2), (left + 3, left + 3), (left + 4, left + 4), (left + 5, left + 5)]
    header_row = top + 1
    for (start, stop), text in zip(positions, headers):
        if stop > start:
            ws.merge_cells(start_row=header_row, start_column=start, end_row=header_row, end_column=stop)
        cell = ws.cell(row=header_row, column=start, value=text)
        cell.font = Font(name=FONT, size=9, bold=True, color="404040")
        cell.alignment = Alignment(horizontal="left" if start == left else "center", indent=1 if start == left else 0)
        for c in range(start, stop + 1):
            ws.cell(row=header_row, column=c).fill = PatternFill("solid", start_color="DDEBF7")

    if not rows:
        ws.merge_cells(start_row=header_row + 1, start_column=left, end_row=header_row + 1, end_column=end)
        cell = ws.cell(row=header_row + 1, column=left, value=empty_text)
        cell.font = Font(name=FONT, size=10, italic=True, color="1E7B3F")
        return

    for r, values in enumerate(rows[:max_rows], start=header_row + 1):
        for (start, stop), value, fmt in zip(positions, values, formats):
            if stop > start:
                ws.merge_cells(start_row=r, start_column=start, end_row=r, end_column=stop)
            if value is not None and not isinstance(value, str) and pd.isna(value):
                value = None
            cell = ws.cell(row=r, column=start, value=value)
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(horizontal="left" if start == left else "right" if fmt not in (None, "status") else "center",
                                       indent=1 if start == left else 0)
            if fmt == "status":
                background, color = next(((bg, fg) for key, (bg, fg) in STATUS_COLORS.items() if key in str(value)),
                                         ("FFFFFF", "333333"))
                cell.fill = PatternFill("solid", start_color=background)
                cell.font = Font(name=FONT, size=10, bold=True, color=color)
            elif fmt:
                cell.number_format = fmt
            for c in range(start, stop + 1):
                ws.cell(row=r, column=c).border = Border(bottom=Side(style="hair", color="BFBFBF"))


# ----------------------------------------------------------------------------
# Collecting the numbers
# ----------------------------------------------------------------------------
def build_dashboard(calc, clean: dict, settings: dict, reports_list: list, bal, images: dict = None) -> DashboardData:
    daily, _, monthly = reports_list
    cur = settings.get("Currency", "")
    as_of = daily.start
    stock, kb = calc.kpis, bal.kpis
    dk, mk = daily.kpis, monthly.kpis

    def money(value) -> str:
        return f"{cur} {value:,.0f}"

    is_today = as_of == pd.Timestamp.today().normalize()
    low, out = stock["low_count"], stock["out_count"]
    level_stock = "red" if out else ("amber" if low else "green")
    level_owed = "red" if kb["over_limit_count"] else ("amber" if kb["receivable_overdue"] > 0 else "normal")

    cards = [
        dict(label="SALES TODAY" if is_today else f"SALES ON {as_of:%d %b %Y}".upper(), value=money(dk["Total_Sales"]),
             sub=f"{dk['Transactions']} sales  |  profit {money(dk['Gross_Profit'])}", level="normal"),
        dict(label=f"SALES IN {monthly.start:%B %Y}".upper(), value=money(mk["Total_Sales"]),
             sub=f"{mk['Transactions']} sales this month", level="normal"),
        dict(label="ESTIMATED GROSS PROFIT (MONTH)", value=money(mk["Gross_Profit"]),
             sub=f"margin {mk['Margin_Pct']:.1f}%", level="green" if mk["Gross_Profit"] > 0 else "normal"),
        dict(label="MONEY RECEIVED THIS MONTH", value=money(mk["Money_In"]),
             sub=f"incl. {money(mk['Credit_Collected'])} old credit", level="normal"),
        dict(label="STOCK VALUE NOW", value=money(stock["total_stock_value"]),
             sub=f"{stock['products']} products", level="normal"),
        dict(label="LOW / OUT OF STOCK", value=f"{low} LOW  |  {out} OUT",
             sub="reorder these items" if (low or out) else "all products are above reorder level", level=level_stock),
        dict(label="CUSTOMERS OWE YOU", value=money(kb["total_receivable"]),
             sub=f"{kb['customers_owing']} customers  |  {money(kb['receivable_overdue'])} over {config.CREDIT_DAYS} days"
             + (f"  |  {kb['over_limit_count']} over limit" if kb["over_limit_count"] else ""), level=level_owed),
        dict(label="YOU OWE SUPPLIERS", value=money(kb["total_payable"]),
             sub=f"{kb['suppliers_owed']} suppliers  |  {money(kb['payable_overdue'])} over {config.CREDIT_DAYS} days",
             level="amber" if kb["payable_overdue"] > 0 else "normal"),
    ]

    st = calc.stock
    low_stock = st[st["Status"] != "OK"].copy()
    low_stock["_order"] = low_stock["Status"].map({"OUT": 0, "LOW": 1})
    low_stock = low_stock.sort_values(["_order", "Current_Stock"]).drop(columns="_order").reset_index(drop=True)

    def chase(table, balance_col):
        owing = table[table[balance_col] > 0.005].copy()
        owing["_d"] = owing["Days_Outstanding"].fillna(-1)
        return owing.sort_values(["_d", balance_col], ascending=[False, False]).drop(columns="_d").head(5).reset_index(drop=True)

    return DashboardData(shop=settings.get("Shop_Name", ""), currency=cur, as_of=as_of, cards=cards,
                         low_stock=low_stock, debtors=chase(bal.customers, "Balance_Due"),
                         products=monthly.tables["by_product"].head(5).reset_index(drop=True),
                         suppliers=chase(bal.suppliers, "Balance_Payable"), images=images or {})