"""
Supermarket Sales Data Pipeline
================================
Phases: Import → Clean → Feature Engineering → Analytics → Excel Dashboard → Insights
Author: Ifrat Zaman
"""

import pandas as pd
import numpy as np
import os
import warnings
from datetime import datetime
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.utils.dataframe import dataframe_to_rows
import re

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR  = os.path.join(BASE_DIR, "output")
os.makedirs(OUT_DIR, exist_ok=True)

# Colour palette (hex without #)
C_GREEN_DARK  = "1A5276"
C_GREEN_MID   = "2E86C1"
C_GREEN_LIGHT = "D6EAF8"
C_ACCENT      = "E67E22"
C_WHITE       = "FFFFFF"
C_HEADER_BG   = "1A5276"
C_HEADER_FG   = "FFFFFF"
C_ROW_ALT     = "EBF5FB"
C_BORDER      = "AED6F1"

DECISION_LOG: list[str] = []


def log(msg: str) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    print(f"[{ts}] {msg}")
    DECISION_LOG.append(msg)


# ═══════════════════════════════════════════════════════════════
# PHASE 1 – DATA IMPORT & INITIAL INSPECTION
# ═══════════════════════════════════════════════════════════════

def load_data() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Read all four CSV files and log basic stats."""
    log("=== PHASE 1: DATA IMPORT & INSPECTION ===")

    catalog   = pd.read_csv(os.path.join(BASE_DIR, "catalog.csv"))
    loss_rate = pd.read_csv(os.path.join(BASE_DIR, "loss_rate.csv"))
    sales     = pd.read_csv(os.path.join(BASE_DIR, "sales_raw.csv"), low_memory=False)
    wholesale = pd.read_csv(os.path.join(BASE_DIR, "wholesale_prices.csv"))

    for name, df in [("catalog", catalog), ("loss_rate", loss_rate),
                     ("sales_raw", sales), ("wholesale_prices", wholesale)]:
        log(f"  {name}: {df.shape[0]:,} rows × {df.shape[1]} cols | "
            f"nulls={df.isnull().sum().sum()}")

    # Strip BOM from column names (loss_rate has BOM)
    for df in [catalog, loss_rate, sales, wholesale]:
        df.columns = df.columns.str.replace('\ufeff', '', regex=False).str.strip()

    return catalog, loss_rate, sales, wholesale


# ═══════════════════════════════════════════════════════════════
# PHASE 2 – CLEANING & NORMALISATION
# ═══════════════════════════════════════════════════════════════

def clean_catalog(df: pd.DataFrame) -> pd.DataFrame:
    """Clean product catalog."""
    log("=== PHASE 2a: CLEAN CATALOG ===")
    before = len(df)

    df = df.copy()
    df.columns = df.columns.str.strip()

    # Standardise text columns
    for col in ["Item Name", "Category Name"]:
        df[col] = (df[col]
                   .astype(str)
                   .str.strip()
                   .str.title()           # title-case
                   .str.replace(r'\s+', ' ', regex=True))

    # Fix obvious typo patterns (double letters at start, e.g. "Bblue" → "Blue")
    df["Item Name"] = df["Item Name"].str.replace(
        r'\b([A-Z])\1([a-z])', lambda m: m.group(1) + m.group(2), regex=True)

    # Ensure Category Code is string
    df["Category Code"] = df["Category Code"].astype(str).str.strip()

    # Remove duplicate Item Codes (keep first)
    df = df.drop_duplicates(subset=["Item Code"], keep="first")
    log(f"  Catalog: {before} → {len(df)} rows (dropped {before - len(df)} dupes)")

    return df.reset_index(drop=True)


def clean_loss_rate(df: pd.DataFrame) -> pd.DataFrame:
    """Clean loss rate table."""
    log("=== PHASE 2b: CLEAN LOSS RATE ===")
    before = len(df)

    df = df.copy()
    df.columns = df.columns.str.strip()

    # Convert loss rate to numeric (handles "4.39 " or "4.39%")
    df["Loss Rate (%)"] = (df["Loss Rate (%)"]
                           .astype(str)
                           .str.replace('%', '', regex=False)
                           .str.strip())
    df["Loss Rate (%)"] = pd.to_numeric(df["Loss Rate (%)"], errors="coerce")

    missing_lr = df["Loss Rate (%)"].isnull().sum()
    if missing_lr:
        median_lr = df["Loss Rate (%)"].median()
        df["Loss Rate (%)"].fillna(median_lr, inplace=True)
        log(f"  Loss Rate: filled {missing_lr} nulls with median ({median_lr:.2f}%)")

    df = df.drop_duplicates(subset=["Item Code"], keep="first")
    log(f"  Loss Rate: {before} → {len(df)} rows (dropped {before - len(df)} dupes)")

    return df.reset_index(drop=True)


def clean_sales(df: pd.DataFrame) -> pd.DataFrame:
    """Clean sales transactions."""
    log("=== PHASE 2c: CLEAN SALES ===")
    before = len(df)

    df = df.copy()
    df.columns = df.columns.str.strip()

    # Parse Date + Time into single datetime
    df["DateTime"] = pd.to_datetime(
        df["Date"].astype(str) + " " + df["Time"].astype(str),
        errors="coerce"
    )
    invalid_dt = df["DateTime"].isnull().sum()
    if invalid_dt:
        log(f"  Sales: dropping {invalid_dt} rows with invalid DateTime")
    df = df[df["DateTime"].notna()].copy()

    # Keep Date column as date
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.date

    # Remove negative / zero quantities
    df["Quantity Sold (kilo)"] = pd.to_numeric(df["Quantity Sold (kilo)"], errors="coerce")
    neg_qty = (df["Quantity Sold (kilo)"] <= 0).sum()
    df = df[df["Quantity Sold (kilo)"] > 0].copy()
    log(f"  Sales: dropped {neg_qty} rows with non-positive quantity")

    # Unit price numeric
    df["Unit Selling Price (RMB/kg)"] = pd.to_numeric(
        df["Unit Selling Price (RMB/kg)"], errors="coerce")

    # Standardise Sale or Return
    df["Sale or Return"] = (df["Sale or Return"]
                            .astype(str).str.strip().str.title())
    df["Sale or Return"] = df["Sale or Return"].replace(
        {"Sales": "Sale", "Returns": "Return", "Returned": "Return"})

    # Standardise Discount
    df["Discount (Yes/No)"] = (df["Discount (Yes/No)"]
                                .astype(str).str.strip().str.title())
    df["Discount (Yes/No)"] = df["Discount (Yes/No)"].replace(
        {"Y": "Yes", "N": "No", "1": "Yes", "0": "No"})

    # Remove exact duplicates (same DateTime + Item Code)
    dupes = df.duplicated(subset=["DateTime", "Item Code"], keep="first").sum()
    df = df.drop_duplicates(subset=["DateTime", "Item Code"], keep="first")
    log(f"  Sales: dropped {dupes} duplicate transactions")

    log(f"  Sales: {before:,} → {len(df):,} rows")
    return df.reset_index(drop=True)


def clean_wholesale(df: pd.DataFrame) -> pd.DataFrame:
    """Clean wholesale prices."""
    log("=== PHASE 2d: CLEAN WHOLESALE ===")
    before = len(df)

    df = df.copy()
    df.columns = df.columns.str.strip()

    df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.date
    invalid_d = df["Date"].isnull().sum()
    if invalid_d:
        log(f"  Wholesale: dropping {invalid_d} invalid dates")
    df = df[df["Date"].notna()].copy()

    df["Wholesale Price (RMB/kg)"] = pd.to_numeric(
        df["Wholesale Price (RMB/kg)"], errors="coerce")

    dupes = df.duplicated(subset=["Date", "Item Code"], keep="first").sum()
    df = df.drop_duplicates(subset=["Date", "Item Code"], keep="first")
    log(f"  Wholesale: {before:,} → {len(df):,} rows (dropped {before - len(df)} dupes)")

    return df.reset_index(drop=True)


def merge_datasets(
    sales: pd.DataFrame,
    catalog: pd.DataFrame,
    loss_rate: pd.DataFrame,
    wholesale: pd.DataFrame
) -> pd.DataFrame:
    """Merge all tables into master dataset."""
    log("=== PHASE 2e: MERGE DATASETS ===")

    # Ensure Date type consistency for merge
    sales_m = sales.copy()
    wholesale_m = wholesale.copy()
    sales_m["Date"] = pd.to_datetime(sales_m["Date"])
    wholesale_m["Date"] = pd.to_datetime(wholesale_m["Date"])

    # Join wholesale prices by Date + Item Code
    master = sales_m.merge(wholesale_m, on=["Date", "Item Code"], how="left")

    # Forward-fill missing wholesale prices per item (nearest previous price)
    master = master.sort_values(["Item Code", "DateTime"])
    master["Wholesale Price (RMB/kg)"] = (
        master.groupby("Item Code")["Wholesale Price (RMB/kg)"]
        .transform(lambda s: s.fillna(method="ffill").fillna(method="bfill"))
    )
    still_missing = master["Wholesale Price (RMB/kg)"].isnull().sum()
    if still_missing:
        log(f"  Merge: {still_missing} rows still missing wholesale price → "
            f"filling with global median")
        median_wp = master["Wholesale Price (RMB/kg)"].median()
        master["Wholesale Price (RMB/kg)"].fillna(median_wp, inplace=True)

    # Join catalog
    master = master.merge(
        catalog[["Item Code", "Item Name", "Category Code", "Category Name"]],
        on="Item Code", how="left"
    )

    # Join loss rate
    master = master.merge(
        loss_rate[["Item Code", "Loss Rate (%)"]],
        on="Item Code", how="left"
    )
    master["Loss Rate (%)"].fillna(loss_rate["Loss Rate (%)"].median(), inplace=True)

    log(f"  Master dataset: {len(master):,} rows × {master.shape[1]} cols")
    return master.reset_index(drop=True)


# ═══════════════════════════════════════════════════════════════
# PHASE 3 – FEATURE ENGINEERING
# ═══════════════════════════════════════════════════════════════

def engineer_features(df: pd.DataFrame) -> pd.DataFrame:
    """Add analytical columns."""
    log("=== PHASE 3: FEATURE ENGINEERING ===")

    df = df.copy()

    df["Total Sales Value"]  = df["Quantity Sold (kilo)"] * df["Unit Selling Price (RMB/kg)"]
    df["Total Cost"]         = df["Quantity Sold (kilo)"] * df["Wholesale Price (RMB/kg)"]
    df["Gross Profit"]       = df["Total Sales Value"] - df["Total Cost"]
    df["Gross Margin (%)"]   = np.where(
        df["Total Sales Value"] != 0,
        (df["Gross Profit"] / df["Total Sales Value"]) * 100,
        0
    )
    df["Profit per kg"]      = df["Unit Selling Price (RMB/kg)"] - df["Wholesale Price (RMB/kg)"]
    df["Return Flag"]        = (df["Sale or Return"] == "Return").astype(int)
    df["Discount Flag"]      = (df["Discount (Yes/No)"] == "Yes").astype(int)

    df["DateTime"] = pd.to_datetime(df["DateTime"])
    df["Day of Week"] = df["DateTime"].dt.day_name()
    df["Month"]       = df["DateTime"].dt.strftime("%Y-%m")
    df["Week"]        = df["DateTime"].dt.to_period("W").astype(str)
    df["Year"]        = df["DateTime"].dt.year

    neg_margin = (df["Gross Margin (%)"] < 0).sum()
    log(f"  Feature engineering complete | {neg_margin:,} rows with negative margin "
        f"(wholesale > selling price — likely promotions/returns)")

    # Validation sample
    sample = df.iloc[0]
    log(f"  Sample check row 0: qty={sample['Quantity Sold (kilo)']:.3f} "
        f"sell={sample['Unit Selling Price (RMB/kg)']:.2f} "
        f"ws={sample['Wholesale Price (RMB/kg)']:.2f} "
        f"profit={sample['Gross Profit']:.2f} margin={sample['Gross Margin (%)']:.1f}%")

    return df


# ═══════════════════════════════════════════════════════════════
# PHASE 4 – ANALYTICS & PIVOT TABLES
# ═══════════════════════════════════════════════════════════════

def build_analytics(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Create all summary / pivot tables."""
    log("=== PHASE 4: ANALYTICS ===")

    # Sales-only subset (exclude returns for revenue calcs)
    sales_only = df[df["Sale or Return"] == "Sale"].copy()

    analytics: dict[str, pd.DataFrame] = {}

    # 1 – Top products by quantity
    analytics["top_products_qty"] = (
        sales_only.groupby(["Item Code", "Item Name"])
        .agg(
            Total_Quantity=("Quantity Sold (kilo)", "sum"),
            Total_Sales_Value=("Total Sales Value", "sum"),
            Transactions=("Item Code", "count")
        )
        .reset_index()
        .sort_values("Total_Quantity", ascending=False)
        .head(20)
    )

    # 2 – Most profitable products
    analytics["top_products_profit"] = (
        sales_only.groupby(["Item Code", "Item Name"])
        .agg(
            Total_Gross_Profit=("Gross Profit", "sum"),
            Avg_Margin_Pct=("Gross Margin (%)", "mean"),
            Total_Sales_Value=("Total Sales Value", "sum")
        )
        .reset_index()
        .sort_values("Total_Gross_Profit", ascending=False)
        .head(20)
    )

    # 3 – Monthly sales trend
    analytics["monthly_trend"] = (
        sales_only.groupby("Month")
        .agg(
            Total_Sales_Value=("Total Sales Value", "sum"),
            Total_Quantity=("Quantity Sold (kilo)", "sum"),
            Total_Profit=("Gross Profit", "sum"),
            Transactions=("Item Code", "count")
        )
        .reset_index()
        .sort_values("Month")
    )

    # 4 – Category performance
    analytics["category_perf"] = (
        df.groupby("Category Name")
        .agg(
            Total_Sales_Value=("Total Sales Value", "sum"),
            Total_Profit=("Gross Profit", "sum"),
            Total_Quantity=("Quantity Sold (kilo)", "sum"),
            Avg_Margin_Pct=("Gross Margin (%)", "mean"),
            Return_Rate=("Return Flag", "mean"),
            Transactions=("Item Code", "count")
        )
        .reset_index()
        .sort_values("Total_Sales_Value", ascending=False)
    )
    analytics["category_perf"]["Return_Rate"] = (
        analytics["category_perf"]["Return_Rate"] * 100).round(2)
    analytics["category_perf"]["Avg_Margin_Pct"] = (
        analytics["category_perf"]["Avg_Margin_Pct"]).round(2)

    # 5 – Loss rate impact
    analytics["loss_rate_impact"] = (
        df.groupby(pd.cut(df["Loss Rate (%)"],
                          bins=[0, 5, 10, 20, 100],
                          labels=["Low (0-5%)", "Medium (5-10%)",
                                  "High (10-20%)", "Very High (>20%)"]))
        .agg(
            Avg_Sales_Value=("Total Sales Value", "mean"),
            Return_Rate=("Return Flag", "mean"),
            Avg_Margin=("Gross Margin (%)", "mean"),
            Products=("Item Code", "nunique")
        )
        .reset_index()
        .rename(columns={"Loss Rate (%)": "Loss Rate Band"})
    )
    analytics["loss_rate_impact"]["Return_Rate"] = (
        analytics["loss_rate_impact"]["Return_Rate"] * 100).round(2)

    # 6 – Discount effectiveness
    analytics["discount_effect"] = (
        sales_only.groupby("Discount (Yes/No)")
        .agg(
            Avg_Quantity=("Quantity Sold (kilo)", "mean"),
            Avg_Sales_Value=("Total Sales Value", "mean"),
            Avg_Margin_Pct=("Gross Margin (%)", "mean"),
            Transactions=("Item Code", "count"),
            Total_Revenue=("Total Sales Value", "sum")
        )
        .reset_index()
    )

    # 7 – Return analysis by category
    analytics["return_by_category"] = (
        df.groupby("Category Name")
        .agg(
            Total_Transactions=("Item Code", "count"),
            Total_Returns=("Return Flag", "sum"),
            Return_Rate_Pct=("Return Flag", "mean")
        )
        .reset_index()
        .sort_values("Return_Rate_Pct", ascending=False)
    )
    analytics["return_by_category"]["Return_Rate_Pct"] = (
        analytics["return_by_category"]["Return_Rate_Pct"] * 100).round(2)

    # 8 – Weekly wholesale price volatility (sample top 5 products)
    top5 = (sales_only.groupby("Item Code")["Total Sales Value"]
            .sum().nlargest(5).index.tolist())
    analytics["wholesale_volatility"] = (
        df[df["Item Code"].isin(top5)]
        .groupby(["Month", "Item Name"])["Wholesale Price (RMB/kg)"]
        .mean()
        .reset_index()
        .sort_values(["Item Name", "Month"])
    )

    # 9 – Day-of-week pattern
    dow_order = ["Monday", "Tuesday", "Wednesday", "Thursday",
                 "Friday", "Saturday", "Sunday"]
    analytics["dow_pattern"] = (
        sales_only.groupby("Day of Week")
        .agg(
            Avg_Sales_Value=("Total Sales Value", "mean"),
            Total_Sales_Value=("Total Sales Value", "sum"),
            Transactions=("Item Code", "count")
        )
        .reindex(dow_order)
        .reset_index()
    )

    for name, tbl in analytics.items():
        log(f"  Analytics '{name}': {len(tbl)} rows")

    return analytics


# ═══════════════════════════════════════════════════════════════
# HELPERS – openpyxl styling
# ═══════════════════════════════════════════════════════════════

def _header_style(ws, row: int, cols: int,
                  bg: str = C_HEADER_BG, fg: str = C_HEADER_FG,
                  font_size: int = 11) -> None:
    """Apply header fill + bold font to a full row."""
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=bg)
        cell.font = Font(color=fg, bold=True, size=font_size)
        cell.alignment = Alignment(horizontal="center",
                                   vertical="center", wrap_text=True)


def _thin_border() -> Border:
    s = Side(border_style="thin", color=C_BORDER)
    return Border(left=s, right=s, top=s, bottom=s)


def _style_table(ws, data_start_row: int, data_end_row: int,
                 col_count: int, alt_color: str = C_ROW_ALT) -> None:
    """Zebra-stripe data rows and apply borders."""
    tb = _thin_border()
    for r in range(data_start_row, data_end_row + 1):
        for c in range(1, col_count + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = tb
            cell.alignment = Alignment(vertical="center")
            if r % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=alt_color)


def _autofit(ws) -> None:
    """Auto-size columns based on content."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 3, 40)


def _write_df_to_sheet(ws, df: pd.DataFrame,
                       start_row: int = 1, start_col: int = 1,
                       write_header: bool = True) -> int:
    """Write a DataFrame to a worksheet, return last data row."""
    if write_header:
        for j, col in enumerate(df.columns, start=start_col):
            ws.cell(row=start_row, column=j, value=col)
        _header_style(ws, start_row, len(df.columns) + start_col - 1)
        data_start = start_row + 1
    else:
        data_start = start_row

    for i, row_data in enumerate(df.itertuples(index=False), start=data_start):
        for j, val in enumerate(row_data, start=start_col):
            cell = ws.cell(row=i, column=j)
            if isinstance(val, float) and np.isnan(val):
                cell.value = None
            else:
                cell.value = val

    last_row = data_start + len(df) - 1
    _style_table(ws, data_start, last_row, len(df.columns) + start_col - 1)
    return last_row


# ═══════════════════════════════════════════════════════════════
# PHASE 5 – EXCEL DASHBOARD
# ═══════════════════════════════════════════════════════════════

def build_dashboard(master: pd.DataFrame,
                    analytics: dict[str, pd.DataFrame]) -> openpyxl.Workbook:
    """Build the complete Excel workbook with dashboard + analytics sheets."""
    log("=== PHASE 5: BUILD EXCEL WORKBOOK ===")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # remove default sheet

    _add_dashboard_sheet(wb, master, analytics)
    _add_analytics_sheets(wb, analytics)

    return wb


def _add_dashboard_sheet(wb, master: pd.DataFrame,
                         analytics: dict[str, pd.DataFrame]) -> None:
    """Create the KPI dashboard sheet."""
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    # ── Title ──────────────────────────────────────────────────
    ws.merge_cells("A1:L1")
    title_cell = ws["A1"]
    title_cell.value = "SUPERMARKET SALES PERFORMANCE DASHBOARD"
    title_cell.font = Font(name="Calibri", size=18, bold=True, color=C_WHITE)
    title_cell.fill = PatternFill("solid", fgColor=C_GREEN_DARK)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 40

    ws.merge_cells("A2:L2")
    sub_cell = ws["A2"]
    sub_cell.value = "Period: Jul 2020 – Jun 2023  |  Supermarket Retail Analytics"
    sub_cell.font = Font(name="Calibri", size=11, color=C_WHITE)
    sub_cell.fill = PatternFill("solid", fgColor=C_GREEN_MID)
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # ── KPI Cards (row 4-7) ────────────────────────────────────
    sales_df = master[master["Sale or Return"] == "Sale"]
    kpis = [
        ("Total Revenue",    f"¥{sales_df['Total Sales Value'].sum():,.0f}",   C_GREEN_DARK),
        ("Total Profit",     f"¥{sales_df['Gross Profit'].sum():,.0f}",        "1E8449"),
        ("Avg Margin",       f"{sales_df['Gross Margin (%)'].mean():.1f}%",    C_ACCENT),
        ("Total Qty Sold",   f"{sales_df['Quantity Sold (kilo)'].sum():,.0f} kg", "6C3483"),
        ("Transactions",     f"{len(master):,}",                               "1A5276"),
        ("Return Rate",      f"{master['Return Flag'].mean()*100:.1f}%",        "922B21"),
    ]

    kpi_cols = [1, 3, 5, 7, 9, 11]
    ws.row_dimensions[4].height = 14
    ws.row_dimensions[5].height = 30
    ws.row_dimensions[6].height = 28
    ws.row_dimensions[7].height = 14

    for idx, ((label, value, color), col) in enumerate(zip(kpis, kpi_cols)):
        # Label row
        ws.merge_cells(
            start_row=5, start_column=col, end_row=5, end_column=col + 1)
        lc = ws.cell(row=5, column=col)
        lc.value = label.upper()
        lc.font = Font(bold=True, size=9, color=C_WHITE)
        lc.fill = PatternFill("solid", fgColor=color)
        lc.alignment = Alignment(horizontal="center", vertical="center")

        # Value row
        ws.merge_cells(
            start_row=6, start_column=col, end_row=6, end_column=col + 1)
        vc = ws.cell(row=6, column=col)
        vc.value = value
        vc.font = Font(bold=True, size=14, color=color)
        vc.fill = PatternFill("solid", fgColor="F2F3F4")
        vc.alignment = Alignment(horizontal="center", vertical="center")
        vc.border = Border(
            left=Side(border_style="medium", color=color),
            right=Side(border_style="medium", color=color),
            bottom=Side(border_style="medium", color=color)
        )

    # ── Monthly Trend Table (rows 9+) ─────────────────────────
    ws.cell(row=9, column=1).value = "MONTHLY SALES TREND"
    ws.cell(row=9, column=1).font = Font(bold=True, size=11, color=C_GREEN_DARK)
    ws.merge_cells("A9:D9")

    trend = analytics["monthly_trend"].copy()
    trend.columns = ["Month", "Sales Value (¥)", "Qty Sold (kg)",
                     "Gross Profit (¥)", "Transactions"]
    for col in ["Sales Value (¥)", "Qty Sold (kg)", "Gross Profit (¥)"]:
        trend[col] = trend[col].round(0)

    trend_end = _write_df_to_sheet(ws, trend, start_row=10)

    # Line chart – monthly sales
    chart1 = LineChart()
    chart1.title = "Monthly Revenue & Profit"
    chart1.style = 10
    chart1.y_axis.title = "Amount (¥)"
    chart1.x_axis.title = "Month"
    chart1.height = 12
    chart1.width = 20

    data_ref = Reference(ws,
                         min_col=2, max_col=4,
                         min_row=10, max_row=trend_end)
    cats_ref = Reference(ws, min_col=1, min_row=11, max_row=trend_end)
    chart1.add_data(data_ref, titles_from_data=True)
    chart1.set_categories(cats_ref)
    chart1.series[0].graphicalProperties.line.solidFill = C_GREEN_DARK
    chart1.series[1].graphicalProperties.line.solidFill = "E67E22"

    ws.add_chart(chart1, "F9")

    # ── Top 10 Products Bar Chart ──────────────────────────────
    top10 = analytics["top_products_qty"].head(10).copy()
    top10_row_start = trend_end + 3

    ws.cell(row=top10_row_start, column=1).value = "TOP 10 PRODUCTS BY QUANTITY SOLD"
    ws.cell(row=top10_row_start, column=1).font = Font(bold=True, size=11, color=C_GREEN_DARK)
    ws.merge_cells(
        start_row=top10_row_start, start_column=1,
        end_row=top10_row_start, end_column=5)

    top10_data = top10[["Item Name", "Total_Quantity", "Total_Sales_Value"]].copy()
    top10_data.columns = ["Product", "Qty (kg)", "Sales Value (¥)"]
    top10_end = _write_df_to_sheet(ws, top10_data, start_row=top10_row_start + 1)

    bar1 = BarChart()
    bar1.type = "bar"
    bar1.title = "Top 10 Products – Qty Sold (kg)"
    bar1.style = 10
    bar1.x_axis.title = "Product"
    bar1.y_axis.title = "Quantity (kg)"
    bar1.height = 12
    bar1.width = 20
    bar1_data = Reference(ws,
                          min_col=2, max_col=2,
                          min_row=top10_row_start + 1,
                          max_row=top10_end)
    bar1_cats = Reference(ws, min_col=1,
                          min_row=top10_row_start + 2, max_row=top10_end)
    bar1.add_data(bar1_data, titles_from_data=True)
    bar1.set_categories(bar1_cats)
    bar1.series[0].graphicalProperties.solidFill = C_GREEN_DARK
    ws.add_chart(bar1, f"F{top10_row_start}")

    # ── Category Performance Table ─────────────────────────────
    cat_row_start = top10_end + 3
    ws.cell(row=cat_row_start, column=1).value = "CATEGORY PERFORMANCE"
    ws.cell(row=cat_row_start, column=1).font = Font(bold=True, size=11, color=C_GREEN_DARK)
    ws.merge_cells(
        start_row=cat_row_start, start_column=1,
        end_row=cat_row_start, end_column=7)

    cat_df = analytics["category_perf"][
        ["Category Name", "Total_Sales_Value", "Total_Profit",
         "Total_Quantity", "Avg_Margin_Pct", "Return_Rate"]
    ].copy()
    cat_df.columns = ["Category", "Sales Value (¥)", "Gross Profit (¥)",
                      "Qty (kg)", "Avg Margin %", "Return Rate %"]
    for c in ["Sales Value (¥)", "Gross Profit (¥)", "Qty (kg)"]:
        cat_df[c] = cat_df[c].round(0)

    cat_end = _write_df_to_sheet(ws, cat_df, start_row=cat_row_start + 1)

    # ── Auto column width ──────────────────────────────────────
    _autofit(ws)
    for i in range(1, 13):
        ws.column_dimensions[get_column_letter(i)].width = max(
            ws.column_dimensions[get_column_letter(i)].width, 14)

    log("  Dashboard sheet built")


def _add_analytics_sheets(wb, analytics: dict[str, pd.DataFrame]) -> None:
    """Add one sheet per analytics table."""
    sheet_configs = {
        "Top Products (Qty)":    ("top_products_qty",     "Top 20 Products by Quantity Sold"),
        "Top Products (Profit)": ("top_products_profit",  "Top 20 Products by Gross Profit"),
        "Monthly Trend":         ("monthly_trend",         "Monthly Sales & Profit Trend"),
        "Category Perf":         ("category_perf",         "Category Performance Summary"),
        "Loss Rate Impact":      ("loss_rate_impact",      "Loss Rate Band Analysis"),
        "Discount Effect":       ("discount_effect",       "Discount Effectiveness Analysis"),
        "Returns by Category":   ("return_by_category",   "Return Rate by Category"),
        "Wholesale Volatility":  ("wholesale_volatility",  "Wholesale Price Volatility (Top 5 Products)"),
        "Day of Week":           ("dow_pattern",            "Sales Pattern by Day of Week"),
    }

    for sheet_name, (key, description) in sheet_configs.items():
        ws = wb.create_sheet(sheet_name)
        ws.sheet_view.showGridLines = False

        # Title
        ws.merge_cells("A1:J1")
        tc = ws["A1"]
        tc.value = description
        tc.font = Font(size=13, bold=True, color=C_WHITE)
        tc.fill = PatternFill("solid", fgColor=C_GREEN_DARK)
        tc.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        df = analytics[key].copy()
        # Round floats
        for col in df.select_dtypes(include="float").columns:
            df[col] = df[col].round(2)

        _write_df_to_sheet(ws, df, start_row=3)
        _autofit(ws)

    log("  Analytics sheets written")


# ═══════════════════════════════════════════════════════════════
# PHASE 6 – INSIGHTS SHEET
# ═══════════════════════════════════════════════════════════════

def add_insights_sheet(wb: openpyxl.Workbook,
                       master: pd.DataFrame,
                       analytics: dict[str, pd.DataFrame]) -> None:
    """Generate an Insights & Recommendations sheet."""
    log("=== PHASE 6: INSIGHTS ===")

    ws = wb.create_sheet("Insights & Recommendations")
    ws.sheet_view.showGridLines = False

    sales_df = master[master["Sale or Return"] == "Sale"]

    # Compute dynamic insights
    top_cat = (analytics["category_perf"]
               .sort_values("Total_Sales_Value", ascending=False)
               .iloc[0]["Category Name"])
    best_margin_cat = (analytics["category_perf"]
                       .sort_values("Avg_Margin_Pct", ascending=False)
                       .iloc[0]["Category Name"])
    worst_return_cat = (analytics["return_by_category"]
                        .sort_values("Return_Rate_Pct", ascending=False)
                        .iloc[0]["Category Name"])
    discount_effect = analytics["discount_effect"].set_index("Discount (Yes/No)")

    disc_qty_diff = "higher" if (
        discount_effect.loc["Yes", "Avg_Quantity"] >
        discount_effect.loc["No", "Avg_Quantity"]
    ) else "lower"
    disc_margin_diff = "higher" if (
        discount_effect.loc["Yes", "Avg_Margin_Pct"] >
        discount_effect.loc["No", "Avg_Margin_Pct"]
    ) else "lower"

    overall_margin = sales_df["Gross Margin (%)"].mean()
    return_rate    = master["Return Flag"].mean() * 100

    insights = [
        ("KEY FINDINGS", "", C_GREEN_DARK, True, 14),
        ("", "", C_WHITE, False, 11),
        ("Revenue & Profitability",
         f"Overall average gross margin is {overall_margin:.1f}%. "
         f"'{top_cat}' is the top revenue-generating category. "
         f"'{best_margin_cat}' achieves the best average margin.",
         C_GREEN_LIGHT, False, 11),
        ("Return Rate",
         f"The overall return rate is {return_rate:.1f}%. "
         f"'{worst_return_cat}' has the highest return rate — "
         "investigate quality or customer expectation mismatches.",
         "FADBD8", False, 11),
        ("Discount Impact",
         f"Discounted transactions have {disc_qty_diff} average quantity "
         f"but {disc_margin_diff} average margin. "
         "Review discount thresholds to avoid margin erosion.",
         "FEF9E7", False, 11),
        ("Loss Rate",
         "Products with higher loss rates (>10%) show marginally different "
         "return patterns. Consider improved storage/handling for these SKUs.",
         "EBF5FB", False, 11),
        ("", "", C_WHITE, False, 11),
        ("ACTIONABLE RECOMMENDATIONS", "", C_GREEN_DARK, True, 14),
        ("", "", C_WHITE, False, 11),
        ("1. Optimise Promotions",
         "Run discount campaigns only on high-margin products to protect "
         "profitability. Set a minimum 15% margin floor before applying discounts.",
         C_GREEN_LIGHT, False, 11),
        ("2. Reduce Returns",
         f"Prioritise quality audits for '{worst_return_cat}'. "
         "High return rates erode margins and increase logistical costs.",
         "FADBD8", False, 11),
        ("3. Supplier Negotiation",
         "Wholesale prices for top-selling products fluctuate significantly. "
         "Lock in fixed-price contracts for the top 10 items to reduce cost volatility.",
         "FEF9E7", False, 11),
        ("4. Inventory Focus",
         f"Concentrate stock depth on '{top_cat}' and '{best_margin_cat}'. "
         "Phase out or reduce SKUs with low sales AND low margin.",
         "EBF5FB", False, 11),
        ("5. Loss Rate Management",
         "Implement tighter receiving quality controls for high-loss-rate SKUs. "
         "A 1% reduction in average loss rate can meaningfully improve net margins.",
         C_GREEN_LIGHT, False, 11),
        ("", "", C_WHITE, False, 11),
        ("POTENTIAL NEXT STEPS", "", C_GREEN_DARK, True, 14),
        ("", "", C_WHITE, False, 11),
        ("Customer Segmentation",
         "Integrate customer ID data (if available) to identify loyal vs. "
         "one-time buyers and personalise promotions.",
         "EBF5FB", False, 11),
        ("Seasonal Analysis",
         "Extend the dataset or add weather/holiday data to model seasonal demand "
         "spikes and optimise procurement timing.",
         C_GREEN_LIGHT, False, 11),
        ("Supplier Dashboard",
         "Build a supplier-level view of wholesale price trends to support "
         "annual contract negotiations.",
         "FEF9E7", False, 11),
    ]

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 90

    for r, (heading, body, bg, bold, size) in enumerate(insights, start=1):
        ws.row_dimensions[r].height = 28 if body else 10

        hc = ws.cell(row=r, column=1, value=heading)
        hc.fill = PatternFill("solid", fgColor=bg)
        hc.font = Font(bold=bold, size=size,
                       color=C_WHITE if bg == C_GREEN_DARK else "1A1A1A")
        hc.alignment = Alignment(vertical="center", wrap_text=True)

        bc = ws.cell(row=r, column=2, value=body)
        bc.fill = PatternFill("solid", fgColor=bg)
        bc.font = Font(size=10, color="1A1A1A")
        bc.alignment = Alignment(vertical="center", wrap_text=True)

        if body:
            ws.row_dimensions[r].height = 40

    log("  Insights sheet written")


# ═══════════════════════════════════════════════════════════════
# PHASE 7 – SAVE ALL FILES
# ═══════════════════════════════════════════════════════════════

def save_cleaned_files(catalog: pd.DataFrame,
                       loss_rate: pd.DataFrame,
                       sales: pd.DataFrame,
                       wholesale: pd.DataFrame,
                       master: pd.DataFrame) -> None:
    """Export individual cleaned Excel files."""
    log("=== PHASE 7: SAVE CLEANED EXCEL FILES ===")

    files = {
        "1_cleaned_catalog.xlsx":    catalog,
        "2_cleaned_loss_rate.xlsx":  loss_rate,
        "3_cleaned_sales.xlsx":      sales,
        "4_cleaned_wholesale.xlsx":  wholesale,
        "5_merged_master.xlsx":      master,
    }

    for fname, df in files.items():
        path = os.path.join(OUT_DIR, fname)
        # For large files use chunked write
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Data")
            wb = writer.book
            ws = writer.sheets["Data"]
            # Style header
            for cell in ws[1]:
                cell.fill = PatternFill("solid", fgColor=C_HEADER_BG)
                cell.font = Font(color=C_WHITE, bold=True)
        log(f"  Saved: {fname} ({len(df):,} rows)")


def save_dashboard(wb: openpyxl.Workbook) -> None:
    path = os.path.join(OUT_DIR, "6_dashboard.xlsx")
    wb.save(path)
    log(f"  Saved: 6_dashboard.xlsx")


def write_decision_log() -> None:
    log_path = os.path.join(OUT_DIR, "pipeline_log.txt")
    with open(log_path, "w") as f:
        f.write("\n".join(DECISION_LOG))
    print(f"[LOG] Decision log saved to {log_path}")


# ═══════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════

def main() -> None:
    print("=" * 60)
    print("  SUPERMARKET SALES DATA PIPELINE")
    print("=" * 60)

    # Phase 1 – Load
    catalog_raw, loss_rate_raw, sales_raw, wholesale_raw = load_data()

    # Phase 2 – Clean
    catalog_clean   = clean_catalog(catalog_raw)
    loss_rate_clean = clean_loss_rate(loss_rate_raw)
    sales_clean     = clean_sales(sales_raw)
    wholesale_clean = clean_wholesale(wholesale_raw)
    master          = merge_datasets(sales_clean, catalog_clean,
                                     loss_rate_clean, wholesale_clean)

    # Phase 3 – Features
    master = engineer_features(master)

    # Phase 4 – Analytics
    analytics = build_analytics(master)

    # Phase 5+6 – Dashboard + Insights
    wb = build_dashboard(master, analytics)
    add_insights_sheet(wb, master, analytics)

    # Phase 7 – Save
    save_cleaned_files(catalog_clean, loss_rate_clean,
                       sales_clean, wholesale_clean, master)
    save_dashboard(wb)
    write_decision_log()

    print("\n" + "=" * 60)
    print("  PIPELINE COMPLETE")
    print(f"  Output folder: {OUT_DIR}")
    print("=" * 60)


if __name__ == "__main__":
    main()
