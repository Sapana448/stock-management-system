"""Matplotlib charts for the dashboard. Each chart is saved as a PNG file in reports/charts/.

Two steps, kept apart on purpose so each can be tested on its own:
    build_chart_data()  -> the numbers behind every chart (plain pandas tables)
    generate_charts()   -> draws one PNG per table

If one chart fails to draw, the others are still made (the problem is written to the log).
"""
from pathlib import Path

import matplotlib

matplotlib.use("Agg")                       # draw straight to files; never open a window
import matplotlib.dates as mdates           # noqa: E402
import matplotlib.pyplot as plt             # noqa: E402  (must come after matplotlib.use)
import pandas as pd                         # noqa: E402
from matplotlib.ticker import FuncFormatter  # noqa: E402

from src import config                      # noqa: E402
from src.logger_setup import get_logger     # noqa: E402
from src.reports import prepare_sales       # noqa: E402

log = get_logger(__name__)

FIG_SIZE = (7.2, 3.6)                       # inches; at 100 dpi = 720 x 360 pixels
DPI = 100
BLUE, GREEN, AMBER, RED, GRAY = "#1F4E78", "#2E8B57", "#F0A30A", "#C00000", "#7F7F7F"
AGE_LABELS = {"Age_0_30": "0-30 days", "Age_31_60": "31-60 days",
              "Age_61_90": "61-90 days", "Age_90_Plus": "Over 90 days"}
AGE_COLORS = [GREEN, "#9ACD32", AMBER, RED]


# ----------------------------------------------------------------------------
# Step 1: the numbers behind each chart
# ----------------------------------------------------------------------------
def build_chart_data(calc, clean: dict, settings: dict, bal, reports_list: list) -> dict:
    """reports_list = [daily, weekly, monthly] from reports.build_all()."""
    sales = prepare_sales(calc, clean)
    sales["Date"] = pd.to_datetime(sales["Date"])          # also works when there are no sales yet
    anchor = reports_list[0].start                       # the report day
    monthly_report = reports_list[2]

    # 1) Monthly sales and profit (from the first month with a sale, at most 12 months)
    last_month = anchor.to_period("M")
    first_month = sales["Date"].min().to_period("M") if len(sales) else last_month
    first_month = max(first_month, last_month - 11)
    months = pd.period_range(first_month, last_month, freq="M")
    by_month = (sales.assign(Month=sales["Date"].dt.to_period("M")).groupby("Month")[["Total_Amount", "Gross_Profit"]]
                .sum().reindex(months, fill_value=0.0))
    monthly = pd.DataFrame({"Month": [m.strftime("%b %Y") for m in months],
                            "Sales": by_month["Total_Amount"].round(2).values,
                            "Gross_Profit": by_month["Gross_Profit"].round(2).values})

    # 2) Daily sales, last 30 days up to the report day
    days = pd.date_range(anchor - pd.Timedelta(days=29), anchor)
    by_day = sales.groupby("Date")["Total_Amount"].sum().reindex(days, fill_value=0.0)
    daily30 = pd.DataFrame({"Date": days, "Sales": by_day.round(2).values})

    # 3) + 4) This month: categories and top products (same numbers as the monthly report)
    category = monthly_report.tables["by_category"][["Category", "Sales"]].copy()
    products = monthly_report.tables["by_product"].head(5)[["Product_Name", "Sales"]].copy()

    # 5) Stock status
    counts = calc.stock["Status"].value_counts()
    stock_status = pd.DataFrame({"Status": ["OK", "LOW", "OUT"],
                                 "Count": [int(counts.get(s, 0)) for s in ("OK", "LOW", "OUT")]})

    # 6) What customers owe, by age of the unpaid bill
    ageing = pd.DataFrame({"Bucket": [AGE_LABELS[b] for b in AGE_LABELS],
                           "Amount": [round(float(bal.customers[b].sum()), 2) for b in AGE_LABELS]})

    return {"monthly": monthly, "daily30": daily30, "category": category, "products": products,
            "stock_status": stock_status, "ageing": ageing, "anchor": anchor, "currency": settings.get("Currency", "")}


# ----------------------------------------------------------------------------
# Step 2: drawing
# ----------------------------------------------------------------------------
def _money(value, _pos=None) -> str:
    return f"{value:,.0f}"


def _short(value: float) -> str:
    return f"{value / 1000:,.0f}k" if abs(value) >= 10_000 else f"{value:,.0f}"


def _new_figure(title: str):
    fig, ax = plt.subplots(figsize=FIG_SIZE)
    ax.set_title(title, fontsize=11, fontweight="bold", loc="left", color="#333333")
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(axis="y", color="#E5E5E5", linewidth=0.8)
    ax.set_axisbelow(True)
    return fig, ax


def _save(fig, path: Path) -> None:
    fig.tight_layout()
    fig.savefig(path, dpi=DPI)
    plt.close(fig)


def _placeholder(title: str, path: Path, message: str = "No data yet") -> None:
    fig, ax = _new_figure(title)
    ax.axis("off")
    ax.text(0.5, 0.5, message, ha="center", va="center", fontsize=14, color=GRAY, transform=ax.transAxes)
    _save(fig, path)


def draw_monthly(data: dict, path: Path) -> None:
    df, cur = data["monthly"], data["currency"]
    title = f"Monthly sales and estimated gross profit ({cur})"
    if df["Sales"].sum() == 0:
        return _placeholder(title, path)
    fig, ax = _new_figure(title)
    x = range(len(df))
    bars = ax.bar(x, df["Sales"], color=BLUE, label="Sales", width=0.6)
    ax.plot(x, df["Gross_Profit"], color=GREEN, marker="o", linewidth=2, label="Gross profit")
    for bar, value in zip(bars, df["Sales"]):
        ax.annotate(_short(value), (bar.get_x() + bar.get_width() / 2, value), ha="center", va="bottom",
                    fontsize=8, xytext=(0, 2), textcoords="offset points")
    ax.set_xticks(list(x))
    ax.set_xticklabels(df["Month"], fontsize=9)
    ax.yaxis.set_major_formatter(FuncFormatter(_money))
    ax.legend(frameon=False, fontsize=9, loc="upper left")
    _save(fig, path)


def draw_daily(data: dict, path: Path) -> None:
    df, cur = data["daily30"], data["currency"]
    title = f"Daily sales, last 30 days ({cur})"
    if df["Sales"].sum() == 0:
        return _placeholder(title, path)
    fig, ax = _new_figure(title)
    ax.bar(df["Date"], df["Sales"], color=BLUE, width=0.8)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
    ax.xaxis.set_major_locator(mdates.DayLocator(interval=4))
    ax.tick_params(axis="x", labelsize=8)
    ax.yaxis.set_major_formatter(FuncFormatter(_money))
    _save(fig, path)


def _horizontal_bars(data_df: pd.DataFrame, label_col: str, value_col: str, title: str, path: Path,
                     colors=None, max_label: int = 30) -> None:
    if data_df.empty or data_df[value_col].sum() == 0:
        return _placeholder(title, path, "No sales this month")
    labels = [str(v)[:max_label] + ("..." if len(str(v)) > max_label else "") for v in data_df[label_col]]
    values = list(data_df[value_col])
    fig, ax = _new_figure(title)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", color="#E5E5E5", linewidth=0.8)
    y = range(len(values))
    bars = ax.barh(list(y), values, color=colors or BLUE, height=0.6)
    ax.set_yticks(list(y))
    ax.set_yticklabels(labels, fontsize=9)
    ax.invert_yaxis()                                    # biggest on top
    ax.xaxis.set_major_formatter(FuncFormatter(_money))
    top = max(values)
    for bar, value in zip(bars, values):
        ax.annotate(f"{value:,.0f}", (value, bar.get_y() + bar.get_height() / 2), va="center", fontsize=8,
                    xytext=(3, 0), textcoords="offset points")
    ax.set_xlim(0, top * 1.18)
    _save(fig, path)


def draw_category(data: dict, path: Path) -> None:
    _horizontal_bars(data["category"], "Category", "Sales",
                     f"Sales by category, this month ({data['currency']})", path)


def draw_products(data: dict, path: Path) -> None:
    _horizontal_bars(data["products"], "Product_Name", "Sales",
                     f"Top 5 products by sales, this month ({data['currency']})", path)


def draw_stock_status(data: dict, path: Path) -> None:
    df = data["stock_status"]
    title = "Stock status (number of products)"
    if df["Count"].sum() == 0:
        return _placeholder(title, path)
    fig, ax = _new_figure(title)
    colors = {"OK": GREEN, "LOW": AMBER, "OUT": RED}
    bars = ax.bar(df["Status"], df["Count"], color=[colors[s] for s in df["Status"]], width=0.5)
    for bar, value in zip(bars, df["Count"]):
        ax.annotate(str(value), (bar.get_x() + bar.get_width() / 2, value), ha="center", va="bottom",
                    fontsize=11, fontweight="bold", xytext=(0, 2), textcoords="offset points")
    ax.set_ylim(0, max(df["Count"].max() * 1.2, 1))
    ax.yaxis.get_major_locator().set_params(integer=True)
    _save(fig, path)


def draw_ageing(data: dict, path: Path) -> None:
    df, cur = data["ageing"], data["currency"]
    title = f"What customers owe, by age of the unpaid bill ({cur})"
    if df["Amount"].sum() == 0:
        return _placeholder(title, path, "Nobody owes you anything")
    fig, ax = _new_figure(title)
    bars = ax.bar(df["Bucket"], df["Amount"], color=AGE_COLORS, width=0.55)
    for bar, value in zip(bars, df["Amount"]):
        ax.annotate(f"{value:,.0f}", (bar.get_x() + bar.get_width() / 2, value), ha="center", va="bottom",
                    fontsize=9, xytext=(0, 2), textcoords="offset points")
    ax.yaxis.set_major_formatter(FuncFormatter(_money))
    ax.set_ylim(0, df["Amount"].max() * 1.2)
    _save(fig, path)


def generate_charts(data: dict, out_dir: Path = None) -> dict:
    """Draws every chart. Returns {chart key: PNG path} for the charts that were made."""
    out_dir = Path(out_dir) if out_dir else config.REPORT_DIR / "charts"
    out_dir.mkdir(parents=True, exist_ok=True)

    plan = [("monthly", "monthly_sales.png", draw_monthly),
            ("daily30", "daily_sales_30d.png", draw_daily),
            ("category", "sales_by_category.png", draw_category),
            ("products", "top_products.png", draw_products),
            ("stock_status", "stock_status.png", draw_stock_status),
            ("ageing", "receivables_ageing.png", draw_ageing)]

    made = {}
    for key, filename, draw in plan:
        path = out_dir / filename
        try:
            draw(data, path)
            made[key] = path
        except Exception as exc:                          # one broken chart must not stop the others
            plt.close("all")
            log.error("Chart '%s' could not be drawn: %s", key, exc)
    log.info("Charts saved: %d of %d in %s", len(made), len(plan), out_dir)
    return made