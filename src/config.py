
"""Central settings: paths, sheet names and constants."""
import os
from pathlib import Path

# Normally the project folder. run_tests.py sets STOCK_SYSTEM_HOME to a temporary folder, so the
# tests can never touch your real data, backups, logs or reports.
BASE_DIR = Path(os.environ.get("STOCK_SYSTEM_HOME") or Path(__file__).resolve().parent.parent)

DATA_DIR = BASE_DIR / "data"
BACKUP_DIR = BASE_DIR / "backups"
LOG_DIR = BASE_DIR / "logs"
REPORT_DIR = BASE_DIR / "reports"

WORKBOOK_PATH = DATA_DIR / "stock_system.xlsx"
LOG_FILE = LOG_DIR / "app.log"

# Sheet names
SHEETS = {
    "products": "Product_Master",
    "purchases": "Purchases",
    "sales": "Sales",
    "stock": "Stock_Summary",
    "customers": "Customers",
    "customer_payments": "Customer_Payments",
    "suppliers": "Suppliers",
    "supplier_payments": "Supplier_Payments",
    "dashboard": "Dashboard",
    "settings": "Settings",
}

CREDIT_DAYS = 30
ERRORS_SHEET = "Errors"

# Owner edits these sheets
INPUT_SHEETS = [
    SHEETS["products"],
    SHEETS["purchases"],
    SHEETS["sales"],
    SHEETS["customers"],
    SHEETS["customer_payments"],
    SHEETS["suppliers"],
    SHEETS["supplier_payments"],
    SHEETS["settings"],
]

# Python overwrites these sheets
OUTPUT_SHEETS = [SHEETS["stock"], SHEETS["dashboard"]]

BACKUP_KEEP_COUNT = 30
DATE_FORMAT = "%Y-%m-%d"
TIMESTAMP_FORMAT = "%Y%m%d_%H%M%S"


def ensure_folders() -> None:
    """Create all working folders if they do not exist."""
    for folder in (DATA_DIR, BACKUP_DIR, LOG_DIR, REPORT_DIR):
        folder.mkdir(parents=True, exist_ok=True)
