# Smart Stock Management and Automation System

A stock, sales, credit and reporting system for **hardware shops, wholesalers and distributors in Nepal**.

The shop owner types into **Excel**. **Python** checks the data, calculates everything and writes the
results back into Excel, plus daily / weekly / monthly reports and a printable dashboard.

Built with Python, Pandas, OpenPyXL and Matplotlib. Developed in VS Code on Windows.

---

## What it does

| | |
|---|---|
| **Products and stock** | Current stock, weighted-average cost, stock value, LOW / OUT alerts |
| **Purchases and sales** | Stock-in and stock-out records; a sale larger than the stock is **blocked** |
| **Estimated gross profit** | Per sale, per product, per category (excluding VAT) |
| **Customer credit (udhaar)** | Who owes what, credit limits, how old each unpaid bill is, who to chase first |
| **Supplier payables** | What you owe each supplier and how old it is |
| **Reports** | Daily, weekly (Sunday to Saturday) and monthly sales reports; credit report |
| **Dashboard** | 8 KPI cards, alert tables and 6 charts on one printable Excel sheet |
| **Safety** | Duplicate-ID and bad-data detection, automatic backup before every run, error log |

## How it works

```
 Excel workbook  --->  load  --->  validate  --->  calculate  --->  reports / charts  --->  Excel
 (you type)            read       reject bad      stock, cost,       daily/weekly/monthly     Stock_Summary,
                       sheets     rows, log       profit, credit     credit report, PNGs      Customers, Dashboard
```

* You edit only the **blue-header** columns. Python fills the **gray** ones.
* A row with a mistake is **rejected and listed on the `Errors` sheet** (with its row number). It is never
  silently changed or deleted.
* A **backup** of the workbook is made before every run (`backups/`).

## Folder structure

```
stock_system/
|-- data/            the workbook (stock_system.xlsx)
|-- backups/         automatic copies, one per run
|-- logs/            app.log (everything that was rejected or went wrong)
|-- reports/         daily_*.xlsx, weekly_*.xlsx, monthly_*.xlsx, credit_report_*.xlsx, charts/
|-- src/             config, loader, validator, calculator, reports, balances, charts, dashboard, ...
|-- tests/           test_phase3.py ... test_phase9.py
|-- main.py          runs everything
|-- run.bat          double-click launcher (Windows)
|-- run_tests.py     runs all tests in one command
`-- README.md, DEMO_SCRIPT.md, requirements.txt
```

---

## First-time setup (Windows + VS Code)

1. Install **Python 3.10 or newer** from python.org. Tick **"Add Python to PATH"**. Install **VS Code** and its Python extension.
2. Open the `stock_system` folder in VS Code, then **Terminal -> New Terminal** and run:

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

If PowerShell blocks the activation script, run once: `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`.
You should now see `(venv)` at the start of the prompt.

3. Build the **sample shop** and run everything:

```powershell
python -m src.sample_data --force
python main.py
```

4. Check that everything works:

```powershell
python run_tests.py
```

The last line should be `ALL TESTS PASSED`.

## Try the demo (sample data)

```powershell
python -m src.sample_data --force            # sample shop: 20 products, 3 months of sales
python -m src.sample_data --errors --force   # same shop with 15 deliberate mistakes
python main.py                               # clean workbook
python main.py --file data\stock_system_with_errors.xlsx   # look at the red Errors sheet
```

Then open `data\stock_system.xlsx` (tabs **Dashboard**, **Stock_Summary**, **Customers**) and the
files in `reports\`. See `DEMO_SCRIPT.md` for a 10-minute walkthrough for shop owners.

---

## Use it in a real shop

**Warning:** `--force` overwrites the file. Never use `--force` on a workbook that holds real data.

1. Create the blank template (replaces the sample workbook, or use `--output data\my_shop.xlsx`):

```powershell
python -m src.sample_data --blank --force
```

2. Open `data\stock_system.xlsx` and follow **START HERE** in the **Settings** sheet:
   * **Settings**: shop name, and `System_Start_Date` (the day you start).
   * **Suppliers**: your suppliers. `Opening_Balance` = what you owe them **today**.
   * **Product_Master**: every product with `Opening_Stock` and `Opening_Cost` (the stock you have today).
   * **Customers**: customers who buy on credit. `Opening_Balance` = what they owe you **today**.
3. **Every day**, add rows under the last row of **Purchases**, **Sales**, **Customer_Payments**,
   **Supplier_Payments**. Use the dropdowns. Use `WALKIN` for ordinary cash customers.
4. **Save and close Excel**, then double-click **`run.bat`**. The workbook opens again with fresh results.
5. Look at the **Errors** sheet. Fix any listed row and run again.

### The sheets

| Sheet | You type | Python fills |
|---|---|---|
| Product_Master | everything | - |
| Purchases | IDs, date, supplier, product, quantity, unit cost, amount paid, invoice | Total_Cost, names |
| Sales | IDs, date, customer, product, quantity, unit price, amount paid, payment type | Total_Amount, names |
| Customers / Suppliers | name, phone, address, PAN, credit limit, **Opening_Balance** | Total, Paid, Balance (gray) |
| Customer_Payments / Supplier_Payments | ID, date, party, amount, method | - |
| Settings | shop name, start date, options | - |
| Stock_Summary, Dashboard, Errors | nothing | everything (rebuilt on every run) |

### What the program checks

Duplicate IDs; unknown products, customers or suppliers; zero or negative quantities; impossible,
missing or future dates; amount paid larger than the total; sales larger than the stock **on that
date** (purchases count first on the same day). A **credit-limit** breach is a warning, not an error.

### How the numbers are calculated

* **Average cost**: moving weighted average. Each sale is costed at the average cost on its own date.
* **Estimated gross profit** = sales - cost of goods sold. It does not include rent, salary, transport
  or discounts given later, so it is an *estimate*.
* **Credit**: payments settle the **oldest** unpaid bill first. The opening balance is the oldest bill.
  A bill older than 30 days (`CREDIT_DAYS` in `src/config.py`) is marked OVERDUE.
* All prices and profits are **excluding VAT**.
* The "as at" date for ageing is the latest transaction in the data.

---

## Commands

| Command | What it does |
|---|---|
| `run.bat` | Runs everything and opens the workbook (double-click) |
| `python main.py` | Runs everything |
| `python main.py --date 2026-12-10` | Reports for another day |
| `python main.py --file data\my_shop.xlsx` | Uses another workbook |
| `python main.py --open` | Opens the workbook in Excel afterwards |
| `python -m src.sample_data --force` | Sample shop |
| `python -m src.sample_data --errors --force` | Sample shop with deliberate mistakes |
| `python -m src.sample_data --blank --force` | Empty template for a real shop |
| `python run_tests.py` | Runs every test in a safe temporary folder |

## Troubleshooting

| Message | Fix |
|---|---|
| `Could not write results: close ... in Excel` | Close the workbook in Excel, run again |
| `Run stopped: Missing sheet(s) / column(s)` | A tab or header was renamed. Rename it back exactly |
| `venv\Scripts\python.exe not found` (run.bat) | Do "First-time setup" |
| `ModuleNotFoundError` | Activate the venv, then `pip install -r requirements.txt` |
| A row is missing from the reports | It is on the **Errors** sheet. Fix it and run again |
| Anything else | Read `logs\app.log` |

## Limits and ideas for the future

* Formulas and dropdowns are pre-filled down to **row 2000** of each sheet. Python reads **all** rows
  (20,000 sales take about 10 seconds), but rows past 2000 have no helper formulas.
* **Year-end rollover is manual**: copy the workbook, set each product's `Opening_Stock` / `Opening_Cost`
  from `Current_Stock` / `Avg_Cost` in Stock_Summary, set each `Opening_Balance` from the balance columns,
  clear the transaction sheets and set a new `System_Start_Date`.
* `VAT_Rate` is stored in Settings but **not used yet** (no VAT report).
* Dates are AD (`2026-12-01`). Bikram Sambat dates are not supported yet.
* One person at a time (it is an Excel file). No barcode scanner, no mobile app.
* Ideas: VAT report, Bikram Sambat dates, an automatic year-end rollover, a Streamlit web page, SQLite.

## Tests

`python run_tests.py` runs all 7 test files (phases 3 to 9) in an isolated temporary folder and never touches your real data.
Each phase has its own file (`tests/test_phase3.py` ... `tests/test_phase9.py`), with hand-calculated
examples that can be checked on paper.

## Phases

1 Architecture - 2 Setup - 3 Sample data - 4 Loader and validator - 5 Stock, cost and profit -
6 Sales reports - 7 Credit and payables - 8 Charts and dashboard - 9 Polish, opening balances,
blank template, launcher, tests, documents.
