"""Superstore Sales Analysis Dashboard.

Reads superstore.csv, cleans the data, calculates KPIs, runs four analyses
(sales trends, products/categories, regions, discounts vs profit), prints key
insights, and saves:
  - Superstore_Analysis.xlsx
  - charts/01_monthly_sales_trend.png ... charts/08_discount_vs_profit.png

Run from any folder with:
    python analysis.py
"""

from __future__ import annotations

import math
import textwrap
from pathlib import Path

import matplotlib

matplotlib.use("Agg")  # Keep chart rendering working on machines without a display.
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.ticker import FuncFormatter
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Project paths and shared settings
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
DATA_PATH = BASE_DIR / "superstore.csv"
OUTPUT_XLSX = BASE_DIR / "Superstore_Analysis.xlsx"
CHARTS_DIR = BASE_DIR / "charts"

REQUIRED_COLUMNS = [
    "Order ID", "Order Date", "Ship Date", "Ship Mode", "Customer ID",
    "Customer Name", "Segment", "Country", "City", "State", "Region",
    "Product ID", "Category", "Sub-Category", "Product Name", "Sales",
    "Quantity", "Discount", "Profit",
]
TEXT_COLUMNS = [
    "Order ID", "Ship Mode", "Customer ID", "Customer Name", "Segment",
    "Country", "City", "State", "Region", "Product ID", "Category",
    "Sub-Category", "Product Name",
]

# Colors used in both the Excel workbook and the charts.
NAVY = "#1F2A44"
BLUE = "#2F5FD0"
TEAL = "#1B9E8F"
GOLD = "#E9A13B"
CORAL = "#E76F51"
MUTED = "#64748B"
TEXT_COLOR = "#1F2937"
GRID_COLOR = "#E6EAF2"
HEADER_FILL = "1F2A44"
SECTION_COLOR = "1F2A44"
ROW_ALT_FILL = "F5F7FB"
LIGHT_RED = "FDEBEC"
LIGHT_GREEN = "E7F5EE"
LIGHT_BLUE = "F2F6FD"
BORDER_COLOR = "DCE2EE"

CATEGORY_COLORS = {
    "Furniture": "#5271E8",
    "Office Supplies": "#1B9E8F",
    "Technology": "#E9A13B",
}
REGION_COLORS = {
    "West": "#2F5FD0",
    "East": "#1B9E8F",
    "Central": "#E9A13B",
    "South": "#E76F51",
}
SEGMENT_COLORS = {
    "Consumer": "#2F5FD0",
    "Corporate": "#1B9E8F",
    "Home Office": "#E9A13B",
}

MONTH_TO_SEASON = {
    12: "Winter (Dec-Feb)", 1: "Winter (Dec-Feb)", 2: "Winter (Dec-Feb)",
    3: "Spring (Mar-May)", 4: "Spring (Mar-May)", 5: "Spring (Mar-May)",
    6: "Summer (Jun-Aug)", 7: "Summer (Jun-Aug)", 8: "Summer (Jun-Aug)",
    9: "Autumn (Sep-Nov)", 10: "Autumn (Sep-Nov)", 11: "Autumn (Sep-Nov)",
}
SEASON_MONTHS = {
    "Winter (Dec-Feb)": "Dec, Jan, Feb",
    "Spring (Mar-May)": "Mar, Apr, May",
    "Summer (Jun-Aug)": "Jun, Jul, Aug",
    "Autumn (Sep-Nov)": "Sep, Oct, Nov",
}

# Excel number formats.
MONEY_FMT = "$#,##0.00"
MONEY_RED_FMT = "$#,##0.00;[Red]-$#,##0.00"
PERCENT_FMT = "0.0%"
GROWTH_FMT = "+0.0%;[Red]-0.0%;0.0%"
NUMBER_FMT = "#,##0"
DECIMAL_FMT = "0.0"
YEAR_FMT = "0"


# ---------------------------------------------------------------------------
# 1. Load and clean data
# ---------------------------------------------------------------------------
def load_and_clean_data(path: Path) -> pd.DataFrame:
    """Read superstore.csv and apply simple, documented data-quality rules."""
    if not path.exists():
        raise FileNotFoundError(
            f"Could not find {path.name}. Keep superstore.csv in the same folder as analysis.py."
        )

    raw = pd.read_csv(path)
    rows_loaded = len(raw)
    raw.columns = [str(col).strip() for col in raw.columns]

    missing_columns = [col for col in REQUIRED_COLUMNS if col not in raw.columns]
    if missing_columns:
        raise ValueError(f"superstore.csv is missing required columns: {missing_columns}")

    # Rule 1: remove exact duplicate rows.
    df = raw.drop_duplicates().copy()
    duplicates_removed = rows_loaded - len(df)
    rows_before_validation = len(df)

    # Rule 2: remove rows with missing values in required columns.
    df = df.dropna(subset=REQUIRED_COLUMNS)

    # Rule 3: strip extra spaces from text fields.
    for col in TEXT_COLUMNS:
        df[col] = df[col].astype(str).str.strip()

    # Rule 4: convert dates and numbers; unparseable values become missing and are dropped.
    df["Order Date"] = pd.to_datetime(df["Order Date"], errors="coerce")
    df["Ship Date"] = pd.to_datetime(df["Ship Date"], errors="coerce")
    for col in ["Sales", "Quantity", "Discount", "Profit"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df.dropna(subset=["Order Date", "Ship Date", "Sales", "Quantity", "Discount", "Profit"])

    # Rule 5: keep only valid business rows.
    df = df[df["Order Date"].between(pd.Timestamp("2023-01-01"), pd.Timestamp("2025-12-31"))]
    df = df[df["Ship Date"] >= df["Order Date"]]
    df = df[(df["Quantity"] > 0) & (df["Sales"] >= 0) & (df["Discount"].between(0, 1))]
    df["Quantity"] = df["Quantity"].astype(int)

    df = df.reset_index(drop=True)
    if df.empty:
        raise ValueError("No valid rows remain after cleaning superstore.csv.")

    invalid_removed = rows_before_validation - len(df)
    print(f"Data loaded:  {rows_loaded:,} rows from {path.name}")
    print(f"Data cleaned: {len(df):,} rows kept | duplicates removed: {duplicates_removed} | invalid rows removed: {invalid_removed}")
    return df


def add_features(df: pd.DataFrame) -> pd.DataFrame:
    """Create the date and helper columns used throughout the analysis."""
    df = df.copy()
    df["Year"] = df["Order Date"].dt.year
    df["Month"] = df["Order Date"].dt.month
    df["Month Name"] = df["Order Date"].dt.strftime("%B")
    df["Year-Month"] = df["Order Date"].dt.strftime("%Y-%m")
    df["YearMonthDate"] = pd.to_datetime(df["Year-Month"] + "-01")
    df["Season"] = df["Month"].map(MONTH_TO_SEASON)
    df["Profit Margin"] = np.where(df["Sales"] > 0, df["Profit"] / df["Sales"], 0.0)
    return df


# ---------------------------------------------------------------------------
# 2. KPI and analysis calculations
# ---------------------------------------------------------------------------
def calculate_kpis(df: pd.DataFrame) -> dict:
    """Calculate the five headline KPIs."""
    total_sales = float(df["Sales"].sum())
    total_profit = float(df["Profit"].sum())
    return {
        "Total Sales": total_sales,
        "Total Profit": total_profit,
        "Total Orders": int(df["Order ID"].nunique()),
        "Total Customers": int(df["Customer ID"].nunique()),
        "Profit Margin": total_profit / total_sales if total_sales else 0.0,
    }


def analyze_sales_trends(df: pd.DataFrame, kpis: dict) -> dict:
    """Analysis 1: monthly trend, yearly growth, and seasonality."""
    # Monthly trend with every month present, even if a month had no orders.
    month_starts = pd.date_range(
        df["Order Date"].min().replace(day=1),
        df["Order Date"].max().replace(day=1),
        freq="MS",
    )
    all_months = pd.DataFrame({"YearMonthDate": month_starts})
    all_months["Year-Month"] = all_months["YearMonthDate"].dt.strftime("%Y-%m")

    monthly = (
        df.groupby("Year-Month", as_index=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
        )
        .rename(columns={"Avg_Discount": "Avg Discount"})
    )
    monthly = all_months.merge(monthly, on="Year-Month", how="left").sort_values("YearMonthDate")
    monthly["Orders"] = monthly["Orders"].fillna(0).astype(int)
    monthly["Sales"] = monthly["Sales"].fillna(0.0)
    monthly["Profit"] = monthly["Profit"].fillna(0.0)
    monthly["Avg Discount"] = monthly["Avg Discount"].fillna(0.0)
    monthly["Profit Margin"] = np.where(monthly["Sales"] > 0, monthly["Profit"] / monthly["Sales"], 0.0)
    monthly = monthly[
        ["YearMonthDate", "Year-Month", "Orders", "Sales", "Profit", "Avg Discount", "Profit Margin"]
    ].reset_index(drop=True)

    # Year-over-year sales and profit growth.
    yearly = (
        df.groupby("Year", as_index=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
        )
        .rename(columns={"Avg_Discount": "Avg Discount"})
        .sort_values("Year")
        .reset_index(drop=True)
    )
    yearly["Profit Margin"] = np.where(yearly["Sales"] > 0, yearly["Profit"] / yearly["Sales"], 0.0)
    yearly["Sales Growth"] = yearly["Sales"].pct_change()
    yearly["Profit Growth"] = yearly["Profit"].pct_change()
    yearly = yearly[
        ["Year", "Orders", "Sales", "Profit", "Avg Discount", "Profit Margin", "Sales Growth", "Profit Growth"]
    ]

    # Average sales, profit, and orders for each calendar month.
    month_totals = (
        df.groupby(["Month", "Month Name"], as_index=False)
        .agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Orders=("Order ID", "nunique"))
        .sort_values("Month")
        .reset_index(drop=True)
    )
    number_of_years = max(1, int(df["Year"].nunique()))
    monthly_avg = pd.DataFrame({
        "Month": month_totals["Month"],
        "Month Name": month_totals["Month Name"],
        "Avg Monthly Sales": month_totals["Sales"] / number_of_years,
        "Avg Monthly Profit": month_totals["Profit"] / number_of_years,
        "Avg Monthly Orders": month_totals["Orders"] / number_of_years,
    })
    peak_idx = int(monthly_avg["Avg Monthly Sales"].idxmax())
    low_idx = int(monthly_avg["Avg Monthly Sales"].idxmin())

    # Season totals, ordered from highest to lowest sales.
    season = (
        df.groupby("Season", as_index=False)
        .agg(Orders=("Order ID", "nunique"), Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    )
    season["Profit Margin"] = np.where(season["Sales"] > 0, season["Profit"] / season["Sales"], 0.0)
    season["Sales Share"] = season["Sales"] / kpis["Total Sales"]
    season["Months"] = season["Season"].map(SEASON_MONTHS)
    season = season[["Season", "Months", "Orders", "Sales", "Profit", "Profit Margin", "Sales Share"]]
    season = season.sort_values("Sales", ascending=False).reset_index(drop=True)

    return {
        "monthly": monthly,
        "yearly": yearly,
        "monthly_avg": monthly_avg,
        "season_summary": season,
        "peak_idx": peak_idx,
        "low_idx": low_idx,
        "peak_month": str(monthly_avg.loc[peak_idx, "Month Name"]),
        "low_month": str(monthly_avg.loc[low_idx, "Month Name"]),
    }


def analyze_products(df: pd.DataFrame, kpis: dict) -> dict:
    """Analysis 2: category, sub-category, top 10, and bottom 5 products."""
    category = (
        df.groupby("Category", as_index=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Quantity=("Quantity", "sum"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
        )
        .rename(columns={"Avg_Discount": "Avg Discount"})
    )
    category["Profit Margin"] = np.where(category["Sales"] > 0, category["Profit"] / category["Sales"], 0.0)
    category["Sales Share"] = category["Sales"] / kpis["Total Sales"]
    category = category[
        ["Category", "Orders", "Quantity", "Sales", "Profit", "Avg Discount", "Profit Margin", "Sales Share"]
    ].sort_values("Sales", ascending=False).reset_index(drop=True)

    sub_category = (
        df.groupby(["Sub-Category", "Category"], as_index=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
        )
        .rename(columns={"Avg_Discount": "Avg Discount"})
    )
    sub_category["Profit Margin"] = np.where(sub_category["Sales"] > 0, sub_category["Profit"] / sub_category["Sales"], 0.0)
    sub_category = sub_category[
        ["Sub-Category", "Category", "Orders", "Sales", "Profit", "Avg Discount", "Profit Margin"]
    ].sort_values("Sales", ascending=False).reset_index(drop=True)

    all_products = (
        df.groupby(["Product Name", "Category", "Sub-Category"], as_index=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Quantity=("Quantity", "sum"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
        )
        .rename(columns={"Avg_Discount": "Avg Discount"})
    )
    all_products["Profit Margin"] = np.where(all_products["Sales"] > 0, all_products["Profit"] / all_products["Sales"], 0.0)
    all_products["Sales Share"] = all_products["Sales"] / kpis["Total Sales"]
    all_products = all_products.sort_values("Sales", ascending=False).reset_index(drop=True)

    top_products = all_products.sort_values("Sales", ascending=False).head(10).copy()
    top_products.insert(0, "Rank", list(range(1, len(top_products) + 1)))
    top_products = top_products[
        ["Rank", "Product Name", "Category", "Sub-Category", "Orders", "Quantity", "Sales", "Profit", "Profit Margin"]
    ].reset_index(drop=True)

    # Lowest total profit first; sales breaks any tie.
    bottom_products = all_products.sort_values(["Profit", "Sales"], ascending=[True, True]).head(5).copy()
    bottom_products.insert(0, "Rank", list(range(1, len(bottom_products) + 1)))
    bottom_products = bottom_products[
        ["Rank", "Product Name", "Category", "Sub-Category", "Orders", "Avg Discount", "Sales", "Profit", "Profit Margin"]
    ].reset_index(drop=True)

    return {
        "category": category,
        "sub_category": sub_category,
        "all_products": all_products,
        "top_products": top_products,
        "bottom_products": bottom_products,
    }


def analyze_discounts(df: pd.DataFrame, all_products: pd.DataFrame) -> dict:
    """Analysis 4: how discount levels relate to profit and margin."""
    band_labels = ["0-10%", "11-20%", "21-30%", "31-40%", "41%+"]
    discount_band = pd.cut(
        df["Discount"],
        bins=[-0.001, 0.10, 0.20, 0.30, 0.40, 1.00],
        labels=band_labels,
    )
    discount_band.name = "Discount Band"

    bands = (
        df.groupby(discount_band, observed=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
            Loss_Making_Orders=("Profit", lambda values: int((values < 0).sum())),
        )
        .reset_index()
        .rename(columns={"Avg_Discount": "Avg Discount", "Loss_Making_Orders": "Loss-Making Orders"})
    )
    bands["Avg Discount"] = bands["Avg Discount"].fillna(0.0)
    bands["Profit Margin"] = np.where(bands["Sales"] > 0, bands["Profit"] / bands["Sales"], 0.0)
    bands = bands[
        ["Discount Band", "Orders", "Sales", "Profit", "Avg Discount", "Profit Margin", "Loss-Making Orders"]
    ]

    high_discount = (
        all_products[all_products["Avg Discount"] >= 0.15]
        .sort_values(["Profit", "Sales"], ascending=[True, True])
        .reset_index(drop=True)
    )

    # Orders with more than 20% discount: the group where average profit turns negative.
    high_discount_orders = df[df["Discount"] > 0.20]
    risk_sales = float(high_discount_orders["Sales"].sum())
    risk_profit = float(high_discount_orders["Profit"].sum())
    risk = {
        "Orders": int(high_discount_orders["Order ID"].nunique()),
        "Sales": risk_sales,
        "Profit": risk_profit,
        "Loss-Making Orders": int((high_discount_orders["Profit"] < 0).sum()),
        "Profit Margin": risk_profit / risk_sales if risk_sales > 0 else 0.0,
    }

    return {
        "bands": bands,
        "corr_margin": float(df["Discount"].corr(df["Profit Margin"])),
        "corr_profit": float(df["Discount"].corr(df["Profit"])),
        "high_discount": high_discount,
        "risk": risk,
    }


def analyze_regions(df: pd.DataFrame, kpis: dict) -> dict:
    """Analysis 3: sales and profit by region and state."""
    region = (
        df.groupby("Region", as_index=False)
        .agg(
            Orders=("Order ID", "nunique"),
            Customers=("Customer ID", "nunique"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Avg_Discount=("Discount", "mean"),
        )
        .rename(columns={"Avg_Discount": "Avg Discount"})
    )
    region["Profit Margin"] = np.where(region["Sales"] > 0, region["Profit"] / region["Sales"], 0.0)
    region["Sales Share"] = region["Sales"] / kpis["Total Sales"]
    # Compare each region's margin with the company average margin.
    region["Performance"] = np.where(
        region["Profit Margin"] >= kpis["Profit Margin"], "High-Profit", "Low-Profit"
    )
    region = region[
        ["Region", "Orders", "Customers", "Sales", "Profit", "Avg Discount", "Profit Margin", "Sales Share", "Performance"]
    ].sort_values("Sales", ascending=False).reset_index(drop=True)

    high_regions = region[region["Performance"] == "High-Profit"].sort_values("Sales", ascending=False)
    low_regions = region[region["Performance"] == "Low-Profit"].sort_values("Sales", ascending=False)

    def summarize_group(label: str, group: pd.DataFrame) -> dict:
        sales = float(group["Sales"].sum())
        profit = float(group["Profit"].sum())
        orders = int(group["Orders"].sum())
        avg_discount = (
            float(np.average(group["Avg Discount"], weights=group["Orders"]))
            if orders > 0
            else 0.0
        )
        return {
            "Group": label,
            "Regions": ", ".join(group["Region"].tolist()),
            "Orders": orders,
            "Sales": sales,
            "Profit": profit,
            "Avg Discount": avg_discount,
            "Profit Margin": profit / sales if sales > 0 else 0.0,
        }

    high_low = pd.DataFrame([
        summarize_group("High-Profit Regions", high_regions),
        summarize_group("Low-Profit Regions", low_regions),
    ])
    high_low = high_low[["Group", "Regions", "Orders", "Sales", "Profit", "Avg Discount", "Profit Margin"]]

    state = (
        df.groupby(["State", "Region"], as_index=False)
        .agg(Orders=("Order ID", "nunique"), Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    )
    state["Profit Margin"] = np.where(state["Sales"] > 0, state["Profit"] / state["Sales"], 0.0)
    state = state[["State", "Region", "Orders", "Sales", "Profit", "Profit Margin"]]
    state = state.sort_values("Sales", ascending=False).reset_index(drop=True)

    top_states = state.head(10).copy()
    top_states.insert(0, "Rank", list(range(1, len(top_states) + 1)))
    top_states["Sales Share"] = top_states["Sales"] / kpis["Total Sales"]
    top_states = top_states[
        ["Rank", "State", "Region", "Sales", "Profit", "Profit Margin", "Sales Share"]
    ].reset_index(drop=True)

    return {
        "region": region,
        "high_regions": high_regions,
        "low_regions": low_regions,
        "high_low": high_low,
        "state": state,
        "top_states": top_states,
        "most_profitable_region": region.sort_values("Profit", ascending=False).iloc[0],
    }


# ---------------------------------------------------------------------------
# 3. Excel workbook helpers
# ---------------------------------------------------------------------------
def set_column_width(ws, column_index: int, width: float) -> None:
    """Increase a column's width only when the new value is wider."""
    letter = get_column_letter(column_index)
    current = ws.column_dimensions[letter].width or 0
    if width > current:
        ws.column_dimensions[letter].width = width


def _excel_hex(color: str) -> str:
    """openpyxl expects a hex value without the leading '#'."""
    return color.lstrip("#")


def _to_excel_value(value):
    """Convert pandas/numpy scalars to plain Python values that openpyxl accepts."""
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(value, np.integer):
        return int(value)
    if isinstance(value, np.floating):
        return float(value)
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    return value


def _display_text(value, fmt: str | None = None) -> str:
    """Estimate how wide a written cell will look in Excel."""
    if value is None:
        return ""
    if isinstance(value, (int, np.integer)) and not isinstance(value, bool):
        if fmt and "%" in fmt:
            return f"{value * 100:.1f}%"
        return f"{int(value):,}"
    if isinstance(value, (float, np.floating)):
        if fmt and "%" in fmt:
            return f"{value * 100:,.1f}%"
        if fmt and "$" in fmt:
            return f"-${abs(value):,.2f}"
        return f"{value:,.1f}"
    return str(value)


def money_text(value: float, decimals: int = 2) -> str:
    """Format money for messages with the minus sign before the dollar sign."""
    sign = "-" if value < 0 else ""
    return f"{sign}${abs(value):,.{decimals}f}"


def _section_title(ws, row: int, title: str, start_col: int = 1) -> None:
    cell = ws.cell(row=row, column=start_col, value=title)
    cell.font = Font(name="Calibri", size=12, bold=True, color=_excel_hex(SECTION_COLOR))
    cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 24


def _style_header(cell) -> None:
    cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=HEADER_FILL)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(bottom=Side(style="thin", color=HEADER_FILL))


def write_sheet_title(ws, title: str, subtitle: str, span: int) -> None:
    """Write the large title in row 1 and the subtitle in row 2."""
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = Font(name="Calibri", size=18, bold=True, color=_excel_hex(NAVY))
    title_cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span)
    subtitle_cell = ws.cell(row=2, column=1, value=subtitle)
    subtitle_cell.font = Font(name="Calibri", size=10, italic=True, color=_excel_hex(MUTED))
    subtitle_cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18


def write_block(
    ws,
    start_row: int,
    title: str,
    data: pd.DataFrame,
    number_formats: dict | None = None,
    row_fills: dict | None = None,
    note: str | None = None,
    start_col: int = 1,
    autofilter: bool = False,
) -> int:
    """Write a titled DataFrame table and return the next free starting row."""
    number_formats = number_formats or {}
    row_fills = row_fills or {}
    columns = list(data.columns)
    n_cols = len(columns)

    _section_title(ws, start_row, title, start_col)
    header_row = start_row + 1
    for j, column in enumerate(columns):
        _style_header(ws.cell(row=header_row, column=start_col + j, value=str(column)))
    ws.row_dimensions[header_row].height = 28

    for i, values in enumerate(data.itertuples(index=False, name=None)):
        excel_row = header_row + 1 + i
        fill_color = row_fills.get(i, ROW_ALT_FILL if i % 2 == 1 else None)
        ws.row_dimensions[excel_row].height = 18
        for j, (column, raw_value) in enumerate(zip(columns, values)):
            value = _to_excel_value(raw_value)
            cell = ws.cell(row=excel_row, column=start_col + j, value=value)
            fmt = number_formats.get(column)
            cell.font = Font(name="Calibri", size=10, color=_excel_hex(TEXT_COLOR))
            cell.border = Border(bottom=Side(style="hair", color=BORDER_COLOR))
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cell.number_format = fmt or NUMBER_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            if fill_color:
                cell.fill = PatternFill("solid", fgColor=fill_color)

            estimated_width = max(len(_display_text(value, fmt)) + 3, len(str(column)) + 3, 11)
            set_column_width(ws, start_col + j, min(estimated_width, 44))

    last_row = header_row + len(data)
    if autofilter:
        first_letter = get_column_letter(start_col)
        last_letter = get_column_letter(start_col + n_cols - 1)
        ws.auto_filter.ref = f"{first_letter}{header_row}:{last_letter}{last_row}"

    next_row = last_row + 2
    if note:
        note_row = last_row + 1
        total_width = sum(
            (ws.column_dimensions[get_column_letter(start_col + j)].width or 12) for j in range(n_cols)
        )
        chars_per_line = max(45, total_width)
        lines = max(1, math.ceil(len(note) / chars_per_line))
        ws.merge_cells(start_row=note_row, start_column=start_col, end_row=note_row, end_column=start_col + n_cols - 1)
        cell = ws.cell(row=note_row, column=start_col, value=note)
        cell.font = Font(name="Calibri", size=9, italic=True, color=_excel_hex(MUTED))
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.row_dimensions[note_row].height = 15 * lines + 4
        next_row = note_row + 2
    return next_row


def write_note_block(ws, start_row: int, title: str, text: str, span: int) -> int:
    """Write an explanatory paragraph merged across several columns."""
    _section_title(ws, start_row, title)
    text_row = start_row + 1
    ws.merge_cells(start_row=text_row, start_column=1, end_row=text_row, end_column=span)
    total_width = sum((ws.column_dimensions[get_column_letter(col)].width or 12) for col in range(1, span + 1))
    chars_per_line = max(60, total_width * 1.0)
    lines = max(1, math.ceil(len(text) / chars_per_line))
    cell = ws.cell(row=text_row, column=1, value=text)
    cell.font = Font(name="Calibri", size=10, color=_excel_hex(TEXT_COLOR))
    cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    for col in range(1, span + 1):
        ws.cell(row=text_row, column=col).border = Border(
            left=Side(style="thin", color="D7E2F2") if col == 1 else None,
            right=Side(style="thin", color="D7E2F2") if col == span else None,
            top=Side(style="thin", color="D7E2F2"),
            bottom=Side(style="thin", color="D7E2F2"),
        )
    ws.row_dimensions[text_row].height = 16 * lines + 12
    return text_row + 3


def write_kpi_block(ws, start_row: int, rows: list[tuple]) -> int:
    """Write the headline KPI table. Each row is (metric, value, number_format, explanation)."""
    _section_title(ws, start_row, "1. Headline KPIs")
    header_row = start_row + 1
    for col, header in enumerate(["Metric", "Value", "What It Means"], start=1):
        _style_header(ws.cell(row=header_row, column=col, value=header))
    ws.row_dimensions[header_row].height = 26

    set_column_width(ws, 1, 26)
    set_column_width(ws, 2, 18)
    set_column_width(ws, 3, 46)

    for i, (metric, value, fmt, explanation) in enumerate(rows):
        excel_row = header_row + 1 + i
        fill_color = ROW_ALT_FILL if i % 2 == 1 else None
        metric_cell = ws.cell(row=excel_row, column=1, value=metric)
        value_cell = ws.cell(row=excel_row, column=2, value=float(value))
        note_cell = ws.cell(row=excel_row, column=3, value=explanation)

        metric_cell.font = Font(name="Calibri", size=10, bold=True, color=_excel_hex(NAVY))
        value_cell.font = Font(name="Calibri", size=11, bold=True, color=_excel_hex(BLUE))
        value_cell.number_format = fmt
        note_cell.font = Font(name="Calibri", size=10, color=_excel_hex(TEXT_COLOR))

        metric_cell.alignment = Alignment(horizontal="left", vertical="center")
        value_cell.alignment = Alignment(horizontal="right", vertical="center")
        note_cell.alignment = Alignment(horizontal="left", vertical="center")

        for cell in (metric_cell, value_cell, note_cell):
            cell.border = Border(bottom=Side(style="hair", color=BORDER_COLOR))
            if fill_color:
                cell.fill = PatternFill("solid", fgColor=fill_color)
        ws.row_dimensions[excel_row].height = 22

    return header_row + len(rows) + 2


def write_insights_block(ws, start_row: int, title: str, rows: list[tuple[str, str]]) -> int:
    """Write a Finding | Result table; the Result column spans columns B:C."""
    _section_title(ws, start_row, title)
    header_row = start_row + 1

    first_header = ws.cell(row=header_row, column=1, value="Finding")
    _style_header(first_header)
    ws.merge_cells(start_row=header_row, start_column=2, end_row=header_row, end_column=3)
    second_header = ws.cell(row=header_row, column=2, value="Result")
    _style_header(second_header)
    ws.row_dimensions[header_row].height = 26

    for i, (finding, result) in enumerate(rows):
        excel_row = header_row + 1 + i
        fill_color = ROW_ALT_FILL if i % 2 == 1 else None

        finding_cell = ws.cell(row=excel_row, column=1, value=finding)
        finding_cell.font = Font(name="Calibri", size=10, bold=True, color=_excel_hex(NAVY))
        finding_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        finding_cell.border = Border(bottom=Side(style="hair", color=BORDER_COLOR))
        if fill_color:
            finding_cell.fill = PatternFill("solid", fgColor=fill_color)

        ws.merge_cells(start_row=excel_row, start_column=2, end_row=excel_row, end_column=3)
        result_cell = ws.cell(row=excel_row, column=2, value=result)
        result_cell.font = Font(name="Calibri", size=10, color=_excel_hex(TEXT_COLOR))
        result_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        result_cell.border = Border(bottom=Side(style="hair", color=BORDER_COLOR))
        if fill_color:
            result_cell.fill = PatternFill("solid", fgColor=fill_color)

        combined_width = (ws.column_dimensions["B"].width or 18) + (ws.column_dimensions["C"].width or 46)
        lines = max(1, math.ceil(len(result) / max(45, combined_width)))
        ws.row_dimensions[excel_row].height = max(22, 15 * lines + 7)

    return header_row + len(rows) + 2


def finish_sheet(ws, tab_color: str, freeze_cell: str | None = "B6") -> None:
    """Apply print-friendly sheet settings shared by all analysis sheets."""
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = _excel_hex(tab_color)
    if freeze_cell:
        ws.freeze_panes = freeze_cell
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_excel(df: pd.DataFrame, kpis: dict, trend: dict, product: dict, region: dict, discount: dict) -> None:
    """Create Superstore_Analysis.xlsx with the five required sheets."""
    wb = Workbook()
    period = f"{df['Order Date'].min():%b %Y} - {df['Order Date'].max():%b %Y}"
    company_margin = kpis["Profit Margin"]
    total_sales = kpis["Total Sales"]
    total_profit = kpis["Total Profit"]

    # ------------------------------------------------------------------ KPIs
    ws = wb.active
    ws.title = "KPIs"
    write_sheet_title(
        ws,
        "Superstore Sales Analysis - KPI Summary",
        f"Period: {period} | {len(df):,} orders | Source: superstore.csv",
        6,
    )
    kpi_rows = [
        ("Total Sales", kpis["Total Sales"], MONEY_FMT, "Net revenue after discounts"),
        ("Total Profit", kpis["Total Profit"], MONEY_RED_FMT, "Revenue minus product cost"),
        ("Total Orders", kpis["Total Orders"], NUMBER_FMT, "Unique orders in the cleaned data"),
        ("Total Customers", kpis["Total Customers"], NUMBER_FMT, "Unique customers who placed an order"),
        ("Profit Margin", kpis["Profit Margin"], PERCENT_FMT, "Total Profit / Total Sales"),
    ]
    row = write_kpi_block(ws, 4, kpi_rows)

    top_sales_cat = product["category"].sort_values("Sales", ascending=False).iloc[0]
    top_profit_cat = product["category"].sort_values("Profit", ascending=False).iloc[0]
    top_region = region["most_profitable_region"]
    top_state = region["top_states"].iloc[0]
    top_product = product["top_products"].iloc[0]
    top_season = trend["season_summary"].iloc[0]
    second_season = trend["season_summary"].iloc[1]
    peak_row = trend["monthly_avg"].loc[trend["peak_idx"]]
    low_row = trend["monthly_avg"].loc[trend["low_idx"]]
    risk = discount["risk"]
    bottom_products = product["bottom_products"]
    high_names = ", ".join(region["high_regions"]["Region"].tolist())
    low_names = ", ".join(region["low_regions"]["Region"].tolist())

    insight_rows = [
        (
            "Most profitable region",
            f"{top_region['Region']} - {money_text(top_region['Profit'], 0)} profit on "
            f"{money_text(top_region['Sales'], 0)} sales ({top_region['Profit Margin']:.1%} margin)",
        ),
        (
            "High-profit vs low-profit regions",
            f"High-profit: {high_names} | Low-profit: {low_names} (company margin: {company_margin:.1%})",
        ),
        (
            "Best-selling category",
            f"{top_sales_cat['Category']} - {money_text(top_sales_cat['Sales'], 0)} sales "
            f"({top_sales_cat['Sales Share']:.1%} of total)",
        ),
        (
            "Most profitable category",
            f"{top_profit_cat['Category']} - {money_text(top_profit_cat['Profit'], 0)} profit "
            f"({top_profit_cat['Profit Margin']:.1%} margin)",
        ),
        (
            "Peak sales month",
            f"{trend['peak_month']} - {money_text(peak_row['Avg Monthly Sales'], 0)} average sales per year",
        ),
        (
            "Lowest sales month",
            f"{trend['low_month']} - {money_text(low_row['Avg Monthly Sales'], 0)} average sales per year",
        ),
        (
            "Highest-selling season",
            f"{top_season['Season']} - {money_text(top_season['Sales'], 0)} sales "
            f"({top_season['Sales Share']:.1%} of total), ahead of {second_season['Season']} "
            f"({money_text(second_season['Sales'], 0)})",
        ),
        (
            "Top product and state",
            f"{top_product['Product Name']} leads products ({money_text(top_product['Sales'], 0)}); "
            f"{top_state['State']} leads states ({money_text(top_state['Sales'], 0)})",
        ),
        (
            "Discount risk",
            f"Orders with 21%+ discounts lost {money_text(abs(risk['Profit']), 0)}; "
            f"{risk['Loss-Making Orders']} of {risk['Orders']} orders were loss-making",
        ),
        (
            "Bottom 5 products",
            f"{int((bottom_products['Profit'] < 0).sum())} of 5 lost money, with a combined profit of "
            f"{money_text(bottom_products['Profit'].sum(), 0)}; see the Top Products sheet",
        ),
    ]
    row = write_insights_block(ws, row, "2. Key Takeaways", insight_rows)
    write_note_block(
        ws,
        row,
        "How to read this workbook",
        "KPIs = headline numbers. Monthly Trend = sales trend, yearly growth, and seasonality. "
        "Category = category, sub-category, and discount-band performance. Region = region/state performance "
        "and high-profit vs low-profit regions. Top Products = top 10 products and bottom 5 low-performing products. "
        "All figures are calculated from the cleaned superstore.csv.",
        6,
    )
    finish_sheet(ws, NAVY, freeze_cell=None)

    # --------------------------------------------------------- Monthly Trend
    ws = wb.create_sheet("Monthly Trend")
    write_sheet_title(
        ws,
        "Sales Trends - Monthly, Yearly & Seasonal",
        "Monthly sales, yearly growth, and seasonality | Jan 2023 - Dec 2025",
        7,
    )
    row = 4
    formats = {
        "Orders": NUMBER_FMT,
        "Sales": MONEY_FMT,
        "Profit": MONEY_RED_FMT,
        "Avg Discount": PERCENT_FMT,
        "Profit Margin": PERCENT_FMT,
        "Year": YEAR_FMT,
        "Sales Growth": GROWTH_FMT,
        "Profit Growth": GROWTH_FMT,
        "Avg Monthly Sales": MONEY_FMT,
        "Avg Monthly Profit": MONEY_RED_FMT,
        "Avg Monthly Orders": DECIMAL_FMT,
        "Sales Share": PERCENT_FMT,
    }
    row = write_block(
        ws, row, "1. Monthly Sales Trend",
        trend["monthly"][["Year-Month", "Orders", "Sales", "Profit", "Avg Discount", "Profit Margin"]],
        number_formats=formats,
    )
    row = write_block(
        ws, row, "2. Yearly Sales Growth",
        trend["yearly"][["Year", "Orders", "Sales", "Profit", "Profit Margin", "Sales Growth", "Profit Growth"]],
        number_formats=formats,
    )
    month_fills = {trend["peak_idx"]: LIGHT_GREEN, trend["low_idx"]: LIGHT_RED}
    row = write_block(
        ws, row, "3. Monthly Seasonality (Average per Month Across All Years)",
        trend["monthly_avg"][["Month Name", "Avg Monthly Sales", "Avg Monthly Profit", "Avg Monthly Orders"]],
        number_formats=formats,
        row_fills=month_fills,
        note=(
            f"Note: Peak month by sales is {trend['peak_month']} "
            f"(${peak_row['Avg Monthly Sales']:,.0f} average per year); lowest month is {trend['low_month']} "
            f"(${low_row['Avg Monthly Sales']:,.0f} average per year). Green = peak, red = low."
        ),
    )
    row = write_block(
        ws, row, "4. Season Summary (Ordered by Sales)",
        trend["season_summary"][["Season", "Months", "Orders", "Sales", "Profit", "Profit Margin", "Sales Share"]],
        number_formats=formats,
        note="Note: Winter = Dec-Feb, Spring = Mar-May, Summer = Jun-Aug, Autumn = Sep-Nov.",
    )
    finish_sheet(ws, BLUE)

    # -------------------------------------------------------------- Category
    ws = wb.create_sheet("Category")
    write_sheet_title(
        ws,
        "Product & Category Analysis",
        "Sales, profit, margin, and discount pressure by category and sub-category",
        8,
    )
    row = 4
    row = write_block(
        ws, row, "1. Sales and Profit by Category",
        product["category"],
        number_formats=formats,
    )
    row = write_block(
        ws, row, "2. Sales and Profit by Sub-Category",
        product["sub_category"],
        number_formats=formats,
    )

    bands = discount["bands"]
    band_fills = {i: LIGHT_RED for i, profit_value in enumerate(bands["Profit"]) if profit_value < 0}
    risk = discount["risk"]
    row = write_block(
        ws, row, "3. Discount vs Profit by Discount Band",
        bands,
        number_formats=formats,
        row_fills=band_fills,
        note=(
            f"Note: Correlation between discount and profit margin = {discount['corr_margin']:.2f}; "
            f"correlation between discount and profit = {discount['corr_profit']:.2f}. "
            "Red rows are the discount bands where total profit is negative."
        ),
    )

    band_margin = {band: float(bands.loc[bands["Discount Band"] == band, "Profit Margin"].iloc[0]) for band in bands["Discount Band"]}
    min_bottom_discount = float(bottom_products["Avg Discount"].min())
    conclusion = (
        "Profit = Sales - Cost. A discount lowers Sales, but the cost of the product stays the same. "
        f"At 0-10% discount, orders earned a {band_margin['0-10%']:.1%} profit margin; at 11-20% the margin fell to "
        f"{band_margin['11-20%']:.1%}; and at 21-30% it turned negative ({band_margin['21-30%']:.1%}). "
        f"Orders with discounts above 20% lost ${abs(risk['Profit']):,.0f} in total, and {risk['Loss-Making Orders']} "
        f"of those {risk['Orders']} orders were loss-making. When the discount is larger than a product's gross margin, "
        "the product is sold below cost. The five loss-making products (see the Top Products sheet) all carry average "
        f"discounts of at least {min_bottom_discount:.1%}, so discount limits or repricing are the first fix to consider."
    )
    row = write_note_block(ws, row, "4. Why Do High Discounts Reduce Profit?", conclusion, span=8)
    finish_sheet(ws, GOLD)

    # ---------------------------------------------------------------- Region
    ws = wb.create_sheet("Region")
    write_sheet_title(
        ws,
        "Regional Performance",
        "Sales and profit by region and state | High-profit vs low-profit regions",
        9,
    )
    row = 4
    high_low = region["high_low"]
    high_sales_share = high_low.loc[0, "Sales"] / total_sales
    high_profit_share = high_low.loc[0, "Profit"] / total_profit
    row = write_block(
        ws, row, "1. Sales and Profit by Region",
        region["region"],
        number_formats=formats,
        note=(
            f"Note: High-Profit = profit margin above the company average ({company_margin:.1%}); "
            "Low-Profit = profit margin below the company average."
        ),
    )
    row = write_block(
        ws, row, "2. High-Profit Regions vs Low-Profit Regions",
        high_low,
        number_formats=formats,
        note=(
            f"Note: High-profit regions generated {high_profit_share:.1%} of total profit from "
            f"{high_sales_share:.1%} of total sales."
        ),
    )
    row = write_block(
        ws, row, "3. Sales and Profit by State",
        region["state"],
        number_formats=formats,
        note="Note: Use the filter arrows on the table header to sort or filter states.",
        autofilter=True,
    )
    top_states_share = region["top_states"]["Sales"].sum() / total_sales
    row = write_block(
        ws, row, "4. Top 10 States by Sales",
        region["top_states"],
        number_formats=formats,
        note=(
            f"Note: The top 10 states generated ${region['top_states']['Sales'].sum():,.0f} in sales "
            f"({top_states_share:.1%} of total)."
        ),
    )
    finish_sheet(ws, TEAL)

    # --------------------------------------------------------- Top Products
    ws = wb.create_sheet("Top Products")
    write_sheet_title(
        ws,
        "Top & Bottom Products",
        "Top 10 products by sales, bottom 5 products by profit, and high-discount products",
        9,
    )
    row = 4
    row = write_block(
        ws, row, "1. Top 10 Products by Sales",
        product["top_products"],
        number_formats=formats,
    )
    bottom_products = product["bottom_products"]
    loss_count = int((bottom_products["Profit"] < 0).sum())
    row = write_block(
        ws, row, "2. Bottom 5 Low-Performing Products (by Total Profit)",
        bottom_products,
        number_formats=formats,
        row_fills={i: LIGHT_RED for i in range(len(bottom_products)) if bottom_products.loc[i, "Profit"] < 0},
        note=(
            f"Note: {loss_count} of 5 bottom products are loss-making, with a combined profit of "
            f"{money_text(bottom_products['Profit'].sum(), 0)}. Their average discounts range from "
            f"{bottom_products['Avg Discount'].min():.1%} to {bottom_products['Avg Discount'].max():.1%}, "
            f"versus {df['Discount'].mean():.1%} overall."
        ),
    )

    high_discount = discount["high_discount"].copy()
    high_discount.insert(0, "Rank", list(range(1, len(high_discount) + 1)))
    high_discount = high_discount[
        ["Rank", "Product Name", "Category", "Orders", "Avg Discount", "Sales", "Profit", "Profit Margin"]
    ]
    high_loss_count = int((high_discount["Profit"] < 0).sum())
    row = write_block(
        ws, row, "3. High-Discount Products (Average Discount >= 15%)",
        high_discount,
        number_formats=formats,
        row_fills={i: LIGHT_RED for i in range(len(high_discount)) if high_discount.loc[i, "Profit"] < 0},
        note=(
            f"Note: {len(high_discount)} products have an average discount of 15% or more; "
            f"{high_loss_count} of them are loss-making (red rows)."
        ),
    )
    finish_sheet(ws, "#6F5BD3")

    wb.properties.title = "Superstore Sales Analysis"
    wb.properties.subject = "Sales, profit, product, region, and discount analysis (2023-2025)"
    wb.properties.creator = "Superstore Sales Analysis"
    wb.save(OUTPUT_XLSX)


# ---------------------------------------------------------------------------
# 4. Chart helpers and the eight charts
# ---------------------------------------------------------------------------
def short_money(value: float, decimals: int = 1) -> str:
    """Format large money values compactly, e.g. 157116 -> $157.1K."""
    sign = "-" if value < 0 else ""
    return f"{sign}${abs(value) / 1000:,.{decimals}f}K"


def currency_formatter(value, _position) -> str:
    """Axis tick formatter: $500 or $10K or -$5K."""
    sign = "-" if value < 0 else ""
    value = abs(value)
    if value >= 1000:
        return f"{sign}${value / 1000:,.0f}K"
    return f"{sign}${value:,.0f}"


def style_axes(ax, title: str, subtitle: str | None = None, grid_axis: str = "y") -> None:
    """Apply the shared chart look: bold left title, light grid, clean spines."""
    ax.set_axisbelow(True)
    ax.grid(False, axis="both")
    ax.grid(True, axis=grid_axis, color=GRID_COLOR, linewidth=0.9, zorder=0)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax.spines[spine].set_color("#CBD5E1")
    ax.tick_params(colors="#475569", labelsize=10)
    ax.set_title(title, loc="left", fontsize=16, fontweight="bold", color=NAVY, pad=28 if subtitle else 12)
    if subtitle:
        ax.text(0, 1.015, subtitle, transform=ax.transAxes, ha="left", va="bottom", fontsize=10, color=MUTED)


def format_currency_axis(ax, axis: str = "y") -> None:
    """Apply the compact dollar formatter to an x or y axis."""
    target = ax.yaxis if axis == "y" else ax.xaxis
    target.set_major_formatter(FuncFormatter(currency_formatter))


def save_chart(fig, filename: str) -> None:
    """Save a figure into charts/ and close it to free memory."""
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    fig.savefig(CHARTS_DIR / filename, dpi=160, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"Chart saved: charts/{filename}")


def chart_monthly_sales_trend(monthly: pd.DataFrame) -> None:
    """Chart 1: monthly sales line with a 3-month moving average."""
    data = monthly.copy()
    data["Moving Average"] = data["Sales"].rolling(3, min_periods=1).mean()

    fig, ax = plt.subplots(figsize=(11.5, 5.8))
    ax.fill_between(data["YearMonthDate"], data["Sales"], color=BLUE, alpha=0.09, zorder=1)
    ax.plot(
        data["YearMonthDate"], data["Sales"], color=BLUE, linewidth=2.4, marker="o",
        markersize=4.5, markeredgecolor="white", markeredgewidth=0.8, label="Monthly Sales", zorder=3,
    )
    ax.plot(
        data["YearMonthDate"], data["Moving Average"], color=CORAL, linewidth=2.1,
        linestyle="--", label="3-Month Moving Average", zorder=4,
    )

    peak = data.loc[data["Sales"].idxmax()]
    ax.scatter([peak["YearMonthDate"]], [peak["Sales"]], s=75, color=CORAL, edgecolor="white", linewidth=1.5, zorder=5)
    ax.annotate(
        f"Peak: {peak['Year-Month']} ({short_money(peak['Sales'])})",
        xy=(peak["YearMonthDate"], peak["Sales"]),
        xytext=(-14, 16),
        textcoords="offset points",
        ha="right",
        va="bottom",
        fontsize=9.5,
        fontweight="bold",
        color=NAVY,
        bbox=dict(boxstyle="round,pad=0.35", facecolor="white", edgecolor="#DCE2EE"),
    )

    style_axes(
        ax,
        "Monthly Sales Trend",
        "Jan 2023 - Dec 2025 | Monthly sales (solid) with a 3-month moving average (dashed)",
        grid_axis="y",
    )
    format_currency_axis(ax, "y")
    ax.set_ylim(0, data["Sales"].max() * 1.25)
    ax.set_xlim(
        data["YearMonthDate"].min() - pd.Timedelta(days=20),
        data["YearMonthDate"].max() + pd.Timedelta(days=20),
    )
    ax.set_ylabel("Sales", fontsize=10.5, color="#475569")
    ax.xaxis.set_major_locator(mdates.MonthLocator(bymonth=[1, 4, 7, 10]))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b\n%Y"))
    ax.legend(loc="upper left", ncol=2, frameon=False, fontsize=9.5, bbox_to_anchor=(0.0, 0.99))
    save_chart(fig, "01_monthly_sales_trend.png")


def chart_sales_by_category(category: pd.DataFrame) -> None:
    """Chart 2: horizontal bars of sales by product category."""
    data = category.sort_values("Sales", ascending=True)
    colors = [CATEGORY_COLORS[name] for name in data["Category"]]

    fig, ax = plt.subplots(figsize=(10.5, 5.2))
    bars = ax.barh(data["Category"], data["Sales"], color=colors, height=0.56, zorder=3)
    top_value = float(data["Sales"].max())
    for bar, value, share in zip(bars, data["Sales"], data["Sales Share"]):
        ax.text(
            bar.get_width() + top_value * 0.015,
            bar.get_y() + bar.get_height() / 2,
            f"{short_money(value)}  ({share:.1%})",
            va="center", ha="left", fontsize=10.5, fontweight="bold", color=NAVY,
        )

    top = data.iloc[-1]
    style_axes(
        ax,
        "Sales by Category",
        f"{top['Category']} leads with {short_money(top['Sales'])} in sales ({top['Sales Share']:.1%} of total)",
        grid_axis="x",
    )
    format_currency_axis(ax, "x")
    ax.set_xlim(0, top_value * 1.30)
    ax.set_xlabel("Sales", fontsize=10.5, color="#475569")
    for label in ax.get_yticklabels():
        label.set_fontweight("bold")
        label.set_color(NAVY)
        label.set_fontsize(11)
    save_chart(fig, "02_sales_by_category.png")


def chart_profit_by_category(category: pd.DataFrame) -> None:
    """Chart 3: vertical bars of profit by product category."""
    data = category.sort_values("Profit", ascending=False).reset_index(drop=True)
    colors = [CATEGORY_COLORS[name] for name in data["Category"]]

    fig, ax = plt.subplots(figsize=(10.2, 5.6))
    bars = ax.bar(data["Category"], data["Profit"], color=colors, width=0.54, zorder=3)
    top_value = float(data["Profit"].max())
    for bar, profit, margin in zip(bars, data["Profit"], data["Profit Margin"]):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + top_value * 0.03,
            f"{short_money(profit)}\n{margin:.1%} margin",
            ha="center", va="bottom", fontsize=10, fontweight="bold", color=NAVY, linespacing=1.2,
        )

    top = data.iloc[0]
    style_axes(
        ax,
        "Profit by Category",
        f"{top['Category']} is the most profitable category with a {top['Profit Margin']:.1%} profit margin",
        grid_axis="y",
    )
    format_currency_axis(ax, "y")
    ax.set_ylim(0, top_value * 1.30)
    ax.set_ylabel("Profit", fontsize=10.5, color="#475569")
    for label in ax.get_xticklabels():
        label.set_fontweight("bold")
        label.set_color(NAVY)
        label.set_fontsize(11)
    save_chart(fig, "03_profit_by_category.png")


def chart_sales_by_region(region: pd.DataFrame) -> None:
    """Chart 4: horizontal bars of sales by region."""
    data = region.sort_values("Sales", ascending=True)
    colors = [REGION_COLORS[name] for name in data["Region"]]

    fig, ax = plt.subplots(figsize=(10.5, 5.2))
    bars = ax.barh(data["Region"], data["Sales"], color=colors, height=0.56, zorder=3)
    top_value = float(data["Sales"].max())
    for bar, value, share in zip(bars, data["Sales"], data["Sales Share"]):
        ax.text(
            bar.get_width() + top_value * 0.015,
            bar.get_y() + bar.get_height() / 2,
            f"{short_money(value)}  ({share:.1%})",
            va="center", ha="left", fontsize=10.5, fontweight="bold", color=NAVY,
        )

    top = data.iloc[-1]
    style_axes(
        ax,
        "Sales by Region",
        f"{top['Region']} leads with {short_money(top['Sales'])} in sales ({top['Sales Share']:.1%} of total)",
        grid_axis="x",
    )
    format_currency_axis(ax, "x")
    ax.set_xlim(0, top_value * 1.30)
    ax.set_xlabel("Sales", fontsize=10.5, color="#475569")
    for label in ax.get_yticklabels():
        label.set_fontweight("bold")
        label.set_color(NAVY)
        label.set_fontsize(11)
    save_chart(fig, "04_sales_by_region.png")


def chart_sales_by_segment(df: pd.DataFrame, kpis: dict) -> None:
    """Chart 5: donut chart of sales by customer segment."""
    data = (
        df.groupby("Segment", as_index=False)["Sales"].sum()
        .sort_values("Sales", ascending=False)
        .reset_index(drop=True)
    )
    colors = [SEGMENT_COLORS[name] for name in data["Segment"]]

    fig, ax = plt.subplots(figsize=(10.0, 5.4))
    wedges, _, autotexts = ax.pie(
        data["Sales"],
        colors=colors,
        startangle=90,
        counterclock=False,
        autopct=lambda pct: f"{pct:.1f}%" if pct >= 4 else "",
        pctdistance=0.82,
        wedgeprops=dict(width=0.36, edgecolor="white", linewidth=2.5),
        textprops=dict(color="white", fontsize=10.5, fontweight="bold"),
    )
    for text in autotexts:
        text.set_color("white")
        text.set_fontweight("bold")

    ax.text(0, 0.08, short_money(kpis["Total Sales"]), ha="center", va="center", fontsize=22, fontweight="bold", color=NAVY)
    ax.text(0, -0.15, "Total Sales", ha="center", va="center", fontsize=10, color=MUTED)

    legend_labels = [
        f"{row['Segment']}   {short_money(row['Sales'])} ({row['Sales'] / kpis['Total Sales']:.1%})"
        for _, row in data.iterrows()
    ]
    ax.legend(
        wedges, legend_labels, loc="center left", bbox_to_anchor=(1.02, 0.5),
        frameon=False, fontsize=10.5, labelcolor=NAVY, handlelength=1.0, handleheight=1.0,
    )
    top = data.iloc[0]
    ax.set_title("Sales by Segment", loc="left", fontsize=16, fontweight="bold", color=NAVY, pad=28)
    ax.text(
        0, 1.015, f"{top['Segment']} customers drive {top['Sales'] / kpis['Total Sales']:.1%} of total sales",
        transform=ax.transAxes, ha="left", va="bottom", fontsize=10, color=MUTED,
    )
    ax.set_aspect("equal")
    save_chart(fig, "05_sales_by_segment.png")


def chart_top_10_states(top_states: pd.DataFrame, kpis: dict) -> None:
    """Chart 6: top 10 states by sales."""
    data = top_states.sort_values("Sales", ascending=True)
    colors = ["#9DB8F5"] * len(data)
    colors[-1] = BLUE  # Highlight the highest-selling state.

    fig, ax = plt.subplots(figsize=(10.8, 5.8))
    bars = ax.barh(data["State"], data["Sales"], color=colors, height=0.66, zorder=3)
    top_value = float(data["Sales"].max())
    for bar, value in zip(bars, data["Sales"]):
        ax.text(
            bar.get_width() + top_value * 0.015,
            bar.get_y() + bar.get_height() / 2,
            short_money(value),
            va="center", ha="left", fontsize=9.5, fontweight="bold", color=NAVY,
        )

    top = data.iloc[-1]
    top_share = top_states["Sales"].sum() / kpis["Total Sales"]
    style_axes(
        ax,
        "Top 10 States by Sales",
        f"{top['State']} leads with {short_money(top['Sales'])}; the top 10 states generate {top_share:.1%} of total sales",
        grid_axis="x",
    )
    format_currency_axis(ax, "x")
    ax.set_xlim(0, top_value * 1.22)
    ax.set_xlabel("Sales", fontsize=10.5, color="#475569")
    for label in ax.get_yticklabels():
        label.set_color(NAVY)
        label.set_fontsize(10.5)
    save_chart(fig, "06_top_10_states.png")


def chart_top_10_products(top_products: pd.DataFrame) -> None:
    """Chart 7: top 10 products by sales."""
    data = top_products.sort_values("Sales", ascending=True)
    wrapped_names = [textwrap.fill(name, width=31) for name in data["Product Name"]]
    colors = ["#9DB8F5"] * len(data)
    colors[-1] = BLUE  # Highlight the best-selling product.

    fig, ax = plt.subplots(figsize=(11.6, 6.8))
    bars = ax.barh(wrapped_names, data["Sales"], color=colors, height=0.66, zorder=3)
    top_value = float(data["Sales"].max())
    for bar, value in zip(bars, data["Sales"]):
        ax.text(
            bar.get_width() + top_value * 0.015,
            bar.get_y() + bar.get_height() / 2,
            short_money(value),
            va="center", ha="left", fontsize=9.5, fontweight="bold", color=NAVY,
        )

    top = data.iloc[-1]
    style_axes(
        ax,
        "Top 10 Products by Sales",
        f"{top['Product Name']} is the best-selling product at {short_money(top['Sales'])}",
        grid_axis="x",
    )
    format_currency_axis(ax, "x")
    ax.set_xlim(0, top_value * 1.22)
    ax.set_xlabel("Sales", fontsize=10.5, color="#475569")
    for label in ax.get_yticklabels():
        label.set_color(NAVY)
        label.set_fontsize(9.5)
    save_chart(fig, "07_top_10_products.png")


def chart_discount_vs_profit(df: pd.DataFrame, bands: pd.DataFrame) -> None:
    """Chart 8: order-level discount vs profit margin, plus band averages."""
    fig, ax = plt.subplots(figsize=(11.2, 6.2))
    for category in ["Furniture", "Office Supplies", "Technology"]:
        subset = df[df["Category"] == category]
        ax.scatter(
            subset["Discount"] * 100,
            subset["Profit Margin"] * 100,
            s=30,
            alpha=0.55,
            color=CATEGORY_COLORS[category],
            edgecolors="none",
            label=category,
            zorder=3,
        )

    band_x = bands["Avg Discount"] * 100
    band_y = bands["Profit Margin"] * 100
    ax.plot(
        band_x,
        band_y,
        color=NAVY,
        linewidth=2.4,
        marker="o",
        markersize=7,
        markerfacecolor="white",
        markeredgewidth=2.0,
        markeredgecolor=NAVY,
        label="Average margin by discount band",
        zorder=5,
    )
    for x_value, y_value in zip(band_x, band_y):
        ax.annotate(
            f"{y_value:+.1f}%",
            xy=(x_value, y_value),
            xytext=(0, 13),
            textcoords="offset points",
            ha="center",
            va="bottom",
            fontsize=9,
            fontweight="bold",
            color=NAVY,
            bbox=dict(boxstyle="round,pad=0.25", facecolor="white", edgecolor="#CBD5E1", alpha=0.95),
            zorder=6,
        )

    ax.axhline(0, color="#475569", linewidth=1.1, linestyle=":", zorder=2)
    ax.axvline(20, color=CORAL, linewidth=1.3, linestyle="--", alpha=0.85, zorder=2)
    ax.text(
        47.5, 40,
        "Above 20% discount,\nthe average margin is negative",
        ha="right", va="top", fontsize=9.5, fontweight="bold", color=CORAL,
        bbox=dict(boxstyle="round,pad=0.45", facecolor="#FFF7F5", edgecolor="#F5C6B8"),
    )

    style_axes(
        ax,
        "Discount vs Profit: Higher Discounts Shrink Margins",
        "Each dot is one order; the dark line shows the average profit margin inside each discount band",
        grid_axis="both",
    )
    ax.set_xlim(-2, 50)
    ax.set_ylim(-78, 48)
    ax.set_xlabel("Discount (%)", fontsize=10.5, color="#475569")
    ax.set_ylabel("Profit Margin (%)", fontsize=10.5, color="#475569")
    ax.xaxis.set_major_formatter(FuncFormatter(lambda value, _position: f"{value:.0f}%"))
    ax.yaxis.set_major_formatter(FuncFormatter(lambda value, _position: f"{value:.0f}%"))
    ax.legend(
        loc="lower left", bbox_to_anchor=(0.0, 0.02), frameon=True, facecolor="white",
        edgecolor="#E2E8F0", fontsize=9, labelcolor=NAVY,
    )
    save_chart(fig, "08_discount_vs_profit.png")


def create_charts(df: pd.DataFrame, kpis: dict, trend: dict, product: dict, region: dict, discount: dict) -> None:
    """Create all eight PNG charts inside the charts/ folder."""
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    chart_monthly_sales_trend(trend["monthly"])
    chart_sales_by_category(product["category"])
    chart_profit_by_category(product["category"])
    chart_sales_by_region(region["region"])
    chart_sales_by_segment(df, kpis)
    chart_top_10_states(region["top_states"], kpis)
    chart_top_10_products(product["top_products"])
    chart_discount_vs_profit(df, discount["bands"])


# ---------------------------------------------------------------------------
# 5. Printed insights
# ---------------------------------------------------------------------------
def print_insights(kpis: dict, trend: dict, product: dict, region: dict, discount: dict) -> None:
    """Print the main findings to the terminal in a readable summary."""
    print("\n" + "=" * 72)
    print("KEY INSIGHTS")
    print("=" * 72)
    print(
        f"KPIs: Sales {money_text(kpis['Total Sales'])} | Profit {money_text(kpis['Total Profit'])} | "
        f"Margin {kpis['Profit Margin']:.1%} | Orders {kpis['Total Orders']:,} | "
        f"Customers {kpis['Total Customers']:,}"
    )

    top_region = region["most_profitable_region"]
    high_names = ", ".join(region["high_regions"]["Region"].tolist())
    low_names = ", ".join(region["low_regions"]["Region"].tolist())
    print("\n1. WHICH REGION IS MOST PROFITABLE?")
    print(
        f"   {top_region['Region']} is the most profitable region: {money_text(top_region['Profit'])} profit "
        f"on {money_text(top_region['Sales'])} sales ({top_region['Profit Margin']:.1%} margin)."
    )
    print(f"   High-profit regions: {high_names} | Low-profit regions: {low_names}")

    print("\n2. WHICH PRODUCTS ARE LOW-PERFORMING? (Bottom 5 by total profit)")
    for _, row in product["bottom_products"].iterrows():
        print(
            f"   {int(row['Rank'])}. {row['Product Name']}: {money_text(row['Profit'])} profit on "
            f"{money_text(row['Sales'])} sales ({row['Avg Discount']:.1%} average discount)"
        )

    print("\n3. SALES TRENDS AND SEASONALITY")
    for _, row in trend["yearly"].iterrows():
        growth = "n/a" if pd.isna(row["Sales Growth"]) else f"{row['Sales Growth']:+.1%}"
        print(
            f"   {int(row['Year'])}: Sales {money_text(row['Sales'], 0)} ({growth} YoY) | "
            f"Profit {money_text(row['Profit'], 0)} | Margin {row['Profit Margin']:.1%}"
        )
    peak_row = trend["monthly_avg"].loc[trend["peak_idx"]]
    low_row = trend["monthly_avg"].loc[trend["low_idx"]]
    top_season = trend["season_summary"].iloc[0]
    print(
        f"   Highest-selling season: {top_season['Season']} with {money_text(top_season['Sales'])} "
        f"({top_season['Sales Share']:.1%} of total sales)."
    )
    print(
        f"   Peak month: {trend['peak_month']} ({money_text(peak_row['Avg Monthly Sales'], 0)} average per year) | "
        f"Low month: {trend['low_month']} ({money_text(low_row['Avg Monthly Sales'], 0)} average per year)."
    )

    print("\n4. PRODUCT AND CATEGORY HIGHLIGHTS")
    top_sales_cat = product["category"].iloc[0]
    top_profit_cat = product["category"].sort_values("Profit", ascending=False).iloc[0]
    print(
        f"   Top-selling category: {top_sales_cat['Category']} - {money_text(top_sales_cat['Sales'])} "
        f"sales ({top_sales_cat['Sales Share']:.1%} share)."
    )
    print(
        f"   Most profitable category: {top_profit_cat['Category']} - {money_text(top_profit_cat['Profit'])} "
        f"profit ({top_profit_cat['Profit Margin']:.1%} margin)."
    )
    top_product = product["top_products"].iloc[0]
    print(f"   Top product: {top_product['Product Name']} - {money_text(top_product['Sales'])} sales.")

    print("\n5. DISCOUNT VS PROFIT (WHY HIGH DISCOUNTS LOWER PROFIT)")
    print(
        f"   Correlation: discount vs profit margin = {discount['corr_margin']:.2f}; "
        f"discount vs profit = {discount['corr_profit']:.2f}."
    )
    for _, row in discount["bands"].iterrows():
        print(
            f"   {row['Discount Band']:>6}: {int(row['Orders']):>3} orders | margin {row['Profit Margin']:+6.1%} | "
            f"profit {money_text(row['Profit']):>11} | loss-making orders {int(row['Loss-Making Orders'])}"
        )
    risk = discount["risk"]
    print(
        f"   Orders with discounts above 20%: {risk['Orders']} orders, {money_text(risk['Profit'])} profit, "
        f"{risk['Loss-Making Orders']} loss-making."
    )
    print(
        "   Why: a discount lowers Sales, but product Cost stays the same. Every extra point of discount "
        "comes directly out of profit, and above the gross margin the order is sold at a loss."
    )

    print("\n6. REGION AND STATE HIGHLIGHTS")
    top_state = region["top_states"].iloc[0]
    print(
        f"   Top state: {top_state['State']} - {money_text(top_state['Sales'])} sales "
        f"({top_state['Sales Share']:.1%} of total)."
    )
    print("=" * 72)


# ---------------------------------------------------------------------------
# 6. Main entry point
# ---------------------------------------------------------------------------
def main() -> None:
    print("Superstore Sales Analysis Dashboard")
    print("-" * 72)

    df = load_and_clean_data(DATA_PATH)
    df = add_features(df)

    kpis = calculate_kpis(df)
    trend = analyze_sales_trends(df, kpis)
    product = analyze_products(df, kpis)
    discount = analyze_discounts(df, product["all_products"])
    region = analyze_regions(df, kpis)

    build_excel(df, kpis, trend, product, region, discount)
    print(f"Workbook saved: {OUTPUT_XLSX.name}")

    create_charts(df, kpis, trend, product, region, discount)
    print_insights(kpis, trend, product, region, discount)


if __name__ == "__main__":
    main()
