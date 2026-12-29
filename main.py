"""Entry point. Pipeline so far:
backup -> load -> validate -> calculate -> sales reports -> credit / payables -> charts + dashboard
-> write results.

Usage:
    python main.py                                          (uses data/stock_system.xlsx)
    python main.py --file data/stock_system_with_errors.xlsx
    python main.py --date 2026-12-10                        (reports around this date)
    python main.py --open                                   (open the workbook in Excel afterwards)
By default the reports are built around the most recent day that has a sale.
Windows: double-click run.bat to do the same without typing.
"""
import argparse
import os
import sys
from pathlib import Path

import pandas as pd

from src import (backup, balances, calculator, charts, config, dashboard, excel_writer, loader, reports,
                 validator)
from src.logger_setup import get_logger

log = get_logger("main")


def main() -> int:
    parser = argparse.ArgumentParser(description="Smart Stock Management System")
    parser.add_argument("--file", default=str(config.WORKBOOK_PATH), help="path of the workbook to process")
    parser.add_argument("--date", default=None, help="report date, YYYY-MM-DD (default: latest day with a sale)")
    parser.add_argument("--open", action="store_true", help="open the workbook in Excel when the run is finished")
    args = parser.parse_args()
    path = Path(args.file).resolve()

    anchor = None
    if args.date:
        try:
            anchor = pd.to_datetime(args.date, format="%Y-%m-%d")
        except ValueError:
            log.error("Invalid --date %r. Use the format YYYY-MM-DD, for example 2026-12-10.", args.date)
            return 1

    log.info("=== Stock system run started: %s ===", path.name)
    config.ensure_folders()

    # 1) Backup first, always
    if backup.create_backup(path) is None:
        log.error("Run stopped: backup failed.")
        return 1

    # 2) Load
    try:
        data = loader.load_all(path)
    except loader.WorkbookError as exc:
        log.error("Run stopped: %s", exc)
        return 1

    backup.prune_old_backups(path, data["settings"]["Backup_Keep_Count"])    # keep as many as Settings says

    # 3) Validate
    result = validator.validate_all(data)
    print("\nVALIDATION SUMMARY")
    print(result.summary.to_string(index=False))
    rejected_rows = int(result.summary["Rejected"].sum())
    print(f"\n{result.error_count} error(s) in {rejected_rows} rejected row(s), "
          f"{result.warning_count} warning(s)")
    if rejected_rows:
        print("NOTE: rejected rows are left out of every number below. Fix them in Excel (see the Errors sheet).")

    # 4) Calculate stock, cost and profit from the accepted rows only
    calc = calculator.calculate(result.clean)
    _print_report(calc, result.settings)

    # 5) Daily / weekly / monthly sales reports (Excel files in the reports folder)
    run = reports.generate_reports(calc, result.clean, result.settings, anchor=anchor)
    _print_reports(run, result.settings)

    # 6) Customer credit and supplier payables
    bal = balances.calculate_balances(result.clean, opening_date=result.settings.get("System_Start_Date"))
    try:
        credit_file = balances.write_credit_report(bal, result.settings)
    except PermissionError:
        credit_file = None
        log.error("Could not save the credit report - close it in Excel and run again.")
    _print_balances(bal, result.settings, credit_file)

    # 7) Charts (PNG files) and the Dashboard sheet
    chart_data = charts.build_chart_data(calc, result.clean, result.settings, bal, run.reports)
    images = charts.generate_charts(chart_data)
    dash = dashboard.build_dashboard(calc, result.clean, result.settings, run.reports, bal, images)
    print(f"DASHBOARD: {len(images)} of 6 charts drawn (reports/charts/). Open the Dashboard sheet in Excel.\n")

    # 8) Write the output sheets back into the workbook
    try:
        excel_writer.write_results(path, result.issues, calc.stock, bal.customers, bal.suppliers, dash)
    except PermissionError:
        log.error("Could not write results: close %s in Excel and run again.", path.name)
        return 1

    log.info("=== Run finished ===")
    if args.open:
        _open_workbook(path)
    return 0


def _open_workbook(path: Path) -> None:
    """Open the workbook in Excel (Windows only; elsewhere just say where it is)."""
    opener = getattr(os, "startfile", None)
    if opener is None:
        log.info("Open %s yourself (automatic opening works on Windows only).", path)
        return
    try:
        opener(str(path))
    except OSError as exc:
        log.warning("Could not open %s automatically: %s", path.name, exc)


def _print_report(calc, settings) -> None:
    money = settings["Currency"]
    k = calc.kpis
    print("\nSTOCK ALERTS (LOW / OUT)")
    alerts = calc.stock[calc.stock["Status"] != "OK"]
    if alerts.empty:
        print("  Nothing is low. All products are above their reorder level.")
    else:
        print(alerts[["Product_ID", "Product_Name", "Current_Stock", "Unit", "Reorder_Level", "Status"]]
              .to_string(index=False))

    print("\nHEADLINE NUMBERS (excluding VAT)")
    print(f"  Stock value now        : {money} {k['total_stock_value']:>14,.2f}")
    print(f"  Total sales            : {money} {k['total_sales']:>14,.2f}")
    print(f"  Cost of goods sold     : {money} {k['total_cogs']:>14,.2f}")
    print(f"  Estimated gross profit : {money} {k['gross_profit']:>14,.2f}  ({k['margin_pct']:.1f}% margin)")

    print("\nTOP 5 PRODUCTS BY ESTIMATED GROSS PROFIT")
    top = calc.profit_by_product.head(5)
    if top.empty:
        print("  No sales yet.")
    else:
        print(top[["Product_ID", "Product_Name", "Qty_Sold", "Sales", "Gross_Profit", "Margin_Pct"]]
              .to_string(index=False))


def _print_reports(run, settings) -> None:
    money = settings["Currency"]
    print("\nSALES REPORTS")
    for r in run.reports:
        k = r.kpis
        period = f"{r.start:%Y-%m-%d}" if r.kind == "daily" else f"{r.start:%Y-%m-%d} to {r.end:%Y-%m-%d}"
        print(f"  {r.kind.capitalize():<8} {period:<25} {k['Transactions']:>4} sales | "
              f"{money} {k['Total_Sales']:>12,.0f} | profit {money} {k['Gross_Profit']:>10,.0f}")
    for path in run.files:
        print(f"    saved: reports/{path.name}")
    for path in run.failed:
        print(f"    NOT saved (file is open in Excel?): reports/{path.name}")
    print()


def _print_balances(bal, settings, credit_file) -> None:
    money, k = settings["Currency"], bal.kpis
    print(f"CREDIT AND PAYABLES (as at {bal.as_of:%Y-%m-%d})")
    print(f"  Customers owe you        : {money} {k['total_receivable']:>14,.2f}  ({k['customers_owing']} customers)")
    print(f"     older than {config.CREDIT_DAYS} days     : {money} {k['receivable_overdue']:>14,.2f}")
    print(f"  You owe suppliers        : {money} {k['total_payable']:>14,.2f}  ({k['suppliers_owed']} suppliers)")
    print(f"     older than {config.CREDIT_DAYS} days     : {money} {k['payable_overdue']:>14,.2f}")

    over = bal.customers[bal.customers["Status"].str.contains("OVER LIMIT")]
    print("\nCUSTOMERS OVER THEIR CREDIT LIMIT")
    if over.empty:
        print("  None.")
    else:
        print(over[["Customer_ID", "Customer_Name", "Balance_Due", "Credit_Limit"]].to_string(index=False))

    owing = bal.customers[bal.customers["Balance_Due"] > 0.005].copy()
    print("\nCHASE FIRST: OLDEST UNPAID CREDIT (top 5)")
    if owing.empty:
        print("  Nobody owes you anything.")
    else:
        owing["_d"] = owing["Days_Outstanding"].fillna(-1)
        top = owing.sort_values("_d", ascending=False).head(5)
        print(top[["Customer_ID", "Customer_Name", "Phone", "Balance_Due", "Oldest_Unpaid_Date",
                   "Days_Outstanding", "Status"]].to_string(index=False))
    if credit_file is not None:
        print(f"\n  saved: reports/{credit_file.name}")
    print()


if __name__ == "__main__":
    sys.exit(main())
