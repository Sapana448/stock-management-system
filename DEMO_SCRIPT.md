# Demo script: Smart Stock Management System (10 minutes)

Audience: a hardware shop owner, wholesaler or distributor. Goal: they see their own problems solved
(stock mistakes, forgotten credit, no idea of profit) and understand what daily use looks like.

## Before the demo (10 minutes, the day before)

```powershell
python -m src.sample_data --force
python -m src.sample_data --errors --force
python main.py
```

* Close Excel. Charge the laptop. Make the Excel window and fonts large.
* Open these in advance (tabs ready): `data\stock_system.xlsx` (Sales, Dashboard),
  the `reports` folder, `data\planted_errors.txt`.
* Know your numbers: sample shop = 20 products, about 245 sales in 3 months.
* Sample names, prices and phone numbers are **fictional**. Say so.

## The 10 minutes

**0:00 - The problem (1 min)**
Ask: "How do you know today how many bags of cement are left? Who owes you money and since when? What
did you earn this month?" Let them answer. Most say: "I check the shelf / my diary / I think so."

**1:00 - You only use Excel (2 min)**
Show the **Sales** sheet. Point out: blue headers = you type; gray = automatic. Click a Product_ID cell:
dropdown. Type a wrong quantity (-5): Excel refuses. Add one real sale on the next empty row, for example
`SAL-0245`, today's date, `WALKIN`, `P001`, quantity 2, price 960, paid 1920, `Cash`.
"Typing this takes 20 seconds. That is all the work."

**3:00 - One click (1 min)**
Save, close Excel, double-click **run.bat**. While it runs: "It first makes a backup, then checks every row."
The workbook opens again by itself.

**4:00 - The dashboard (2 min)**
Show **Dashboard**: sales today / this month, estimated gross profit, stock value.
Point at the red **LOW / OUT** card and the table: "These are the items to order today."
Show **Chase first**: customers with the oldest unpaid bill first, OVERDUE in yellow.
"Not a guess: the program counted every bill and every payment."

**6:00 - It catches mistakes (1.5 min)**
```powershell
python main.py --file data\stock_system_with_errors.xlsx
```
Open the red **Errors** sheet. Show: duplicate sale ID, selling 25 drills when 11 are in stock, an
unknown customer, an impossible date. "Each mistake has its exact Excel row. Nothing is deleted. The
wrong rows are simply kept out of the numbers until you fix them."

**7:30 - Reports and credit (1.5 min)**
Open `reports\weekly_...xlsx` (Summary and Daily_Trend) and `credit_report_...xlsx` (Receivables: name,
phone, amount, how old). "Print this on Sunday morning and call the first five."

**9:00 - Safety and next step (1 min)**
Show the `backups` folder: "A copy before every run." Say what a first week looks like: we enter your
products, your stock and what customers owe you today (Opening_Balance), then you start typing sales.

## Five-minute version
Sales sheet (1) -> run.bat (1) -> Dashboard (2) -> Errors sheet (1).

## Questions owners ask (honest answers)

| Question | Answer |
|---|---|
| Is the profit exact? | It is an **estimate**: sales minus the average purchase cost, excluding VAT. Rent, salary and transport are not included. |
| What about VAT? | Prices are entered excluding VAT. A VAT report is **not built yet**. |
| Can I use Nepali (BS) dates? | Not yet. Dates are `2026-12-01`. It can be added. |
| Can two people enter data? | One person at a time (it is one Excel file). Others can type on another copy that is merged later. |
| I already have credit (udhaar) on my books. | Type it as `Opening_Balance` for each customer and supplier on the start day. |
| Is my data safe? | A backup is made before every run; wrong rows are never deleted; nothing leaves your computer. |
| What if Excel is open? | The program says "close it in Excel and run again" and changes nothing. |
| How many rows can it handle? | Tested with 20,000 sales: about 10 seconds. |
| Do I need internet? | No. |
| What if I make a typing mistake? | Excel dropdowns prevent most. The rest appear on the Errors sheet with the row number. |

## After the demo
Write down what they asked for that is not built (their words). That list is your next version.
