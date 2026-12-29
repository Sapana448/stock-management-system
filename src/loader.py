"""Reads the Excel workbook into pandas DataFrames.

The loader only READS and TIDIES. It does not judge whether a record is right or wrong
(that is validator.py's job). What it does:
  * checks that every required sheet and column exists
  * keeps only the columns the owner types (ignores auto columns like Product_Name)
  * strips spaces, turns empty text into "missing"
  * drops completely empty rows (the pre-formatted rows down to row 2000)
  * adds Excel_Row so every error can say exactly which row to fix
  * RECALCULATES Total_Cost / Total_Amount itself, never trusting Excel's formula cells
"""
from pathlib import Path

import pandas as pd

from src import config
from src.logger_setup import get_logger

log = get_logger(__name__)
S = config.SHEETS


class WorkbookError(Exception):
    """The workbook cannot be read at all (missing file, sheet or column)."""


# Columns the owner types, per sheet (auto columns are deliberately left out)
INPUT_COLUMNS = {
    "products": ["Product_ID", "Product_Name", "Category", "Brand", "Unit", "Opening_Stock",
                 "Opening_Cost", "Selling_Price", "Reorder_Level", "Supplier_ID", "Status"],
    "purchases": ["Purchase_ID", "Date", "Supplier_ID", "Product_ID", "Quantity", "Unit_Cost",
                  "Amount_Paid", "Invoice_No"],
    "sales": ["Sale_ID", "Date", "Customer_ID", "Product_ID", "Quantity", "Unit_Price",
              "Amount_Paid", "Payment_Type"],
    "customers": ["Customer_ID", "Customer_Name", "Phone", "Address", "PAN_No", "Credit_Limit"],
    "customer_payments": ["Payment_ID", "Date", "Customer_ID", "Amount", "Method", "Remarks"],
    "suppliers": ["Supplier_ID", "Supplier_Name", "Phone", "Address", "PAN_No"],
    "supplier_payments": ["Payment_ID", "Date", "Supplier_ID", "Amount", "Method", "Remarks"],
}

# Columns that may be missing in older workbooks (they are then treated as empty).
# Opening_Balance = what the customer owed you / you owed the supplier on the day you started.
OPTIONAL_COLUMNS = {"customers": ["Opening_Balance"], "suppliers": ["Opening_Balance"]}

# Columns that hold IDs / codes / phone numbers. They are always treated as text
# (otherwise pandas turns the phone number 9851000001 into the decimal 9851000001.0).
CODE_COLUMNS = {"Product_ID", "Supplier_ID", "Customer_ID", "Purchase_ID", "Sale_ID",
                "Payment_ID", "Invoice_No", "Phone", "PAN_No"}
                
SETTING_DEFAULTS = {
    "Shop_Name": "My Hardware Shop",
    "Currency": "NPR",
    "VAT_Rate": 13.0,
    "Low_Stock_Default": 20,
    "Backup_Keep_Count": 30,
    "Allow_Negative_Stock": False,
    "System_Start_Date": None,
    "Week_Start_Day": "Sunday",
}


def _clean_text(value):
    """Strip spaces. Empty text becomes NaN. 1001.0 becomes '1001'."""
    if value is None:
        return float("nan")
    if isinstance(value, float):
        if pd.isna(value):
            return value
        return str(int(value)) if value.is_integer() else str(value)
    if isinstance(value, str):
        value = value.strip()
        return value if value else float("nan")
    return value


def _read_settings(df: pd.DataFrame) -> dict:
    """Turn the Settings sheet into a dictionary with proper types."""
    if not {"Setting", "Value"} <= set(df.columns):
        raise WorkbookError("Settings sheet must have the columns 'Setting' and 'Value'.")
    raw = {str(k).strip(): v for k, v in zip(df["Setting"], df["Value"]) if not pd.isna(k)}
    settings = dict(SETTING_DEFAULTS)

    for key, default in SETTING_DEFAULTS.items():
        if key not in raw or pd.isna(raw[key]):
            log.warning("Setting '%s' is missing. Using default: %s", key, default)
            continue
        value = raw[key]
        try:
            if key == "Allow_Negative_Stock":
                settings[key] = str(value).strip().lower() in ("yes", "true", "1", "y")
            elif key == "System_Start_Date":
                settings[key] = pd.Timestamp(value).normalize()
            elif isinstance(default, bool):
                settings[key] = bool(value)
            elif isinstance(default, int):
                settings[key] = int(value)
            elif isinstance(default, float):
                settings[key] = float(value)
            else:
                settings[key] = str(value).strip()
        except (ValueError, TypeError):
            log.warning("Setting '%s' has an invalid value (%r). Using default: %s", key, value, default)
    return settings


def load_all(path: Path) -> dict:
    """Read the workbook. Returns a dict of DataFrames plus 'settings' (a dict).
    Raises WorkbookError if the file cannot be used."""
    path = Path(path)
    if not path.exists():
        raise WorkbookError(f"Workbook not found: {path}")

    needed = {key: S[key] for key in INPUT_COLUMNS}
    needed["settings"] = S["settings"]

    try:
        # 'with' closes the file afterwards, so Windows lets us save it again later
        with pd.ExcelFile(path, engine="openpyxl") as xl:
            missing = [name for name in needed.values() if name not in xl.sheet_names]
            if missing:
                raise WorkbookError("Missing sheet(s): " + ", ".join(missing))
            raw = {key: xl.parse(sheet) for key, sheet in needed.items()}
    except PermissionError:
        raise WorkbookError("The workbook is locked. Close it in Excel and try again.")
    except WorkbookError:
        raise
    except Exception as exc:  # corrupt file, not an xlsx, etc.
        raise WorkbookError(f"Could not read the workbook: {exc}")

    data = {"settings": _read_settings(raw["settings"])}

    for key, columns in INPUT_COLUMNS.items():
        df = raw[key]
        absent = [c for c in columns if c not in df.columns]
        if absent:
            raise WorkbookError(f"Sheet '{S[key]}' is missing column(s): {', '.join(absent)}")
        for optional in OPTIONAL_COLUMNS.get(key, []):
            if optional not in df.columns:
                df[optional] = float("nan")
        columns = columns + OPTIONAL_COLUMNS.get(key, [])

        df = df[columns].copy()
        df.insert(0, "Excel_Row", df.index + 2)          # row 1 is the header
        for col in columns:
            numeric_or_date = (pd.api.types.is_numeric_dtype(df[col])
                               or pd.api.types.is_datetime64_any_dtype(df[col]))
            if col in CODE_COLUMNS or not numeric_or_date:    # text columns: strip spaces
                df[col] = df[col].map(_clean_text)
        df = df.dropna(how="all", subset=columns).reset_index(drop=True)
        data[key] = df

    # Never trust Excel's formula columns: recalculate them here.
    p, s = data["purchases"], data["sales"]
    p["Total_Cost"] = pd.to_numeric(p["Quantity"], errors="coerce") * pd.to_numeric(p["Unit_Cost"], errors="coerce")
    s["Total_Amount"] = pd.to_numeric(s["Quantity"], errors="coerce") * pd.to_numeric(s["Unit_Price"], errors="coerce")

    log.info("Loaded %s | products=%d purchases=%d sales=%d customers=%d suppliers=%d "
             "customer_payments=%d supplier_payments=%d", path.name,
             len(data["products"]), len(p), len(s), len(data["customers"]), len(data["suppliers"]),
             len(data["customer_payments"]), len(data["supplier_payments"]))
    return data