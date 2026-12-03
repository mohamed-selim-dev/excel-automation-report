"""
Excel Automation: merge + clean + report
----------------------------------------
Takes every Excel/CSV file in a folder (e.g. one file per branch),
cleans and standardises the data, merges it, and builds a ready-to-send
Excel report with a summary, pivot tables and a chart.

Usage:
    python excel_report.py                          # reads ./input, writes sales_report.xlsx
    python excel_report.py --input data --output report.xlsx
"""

import argparse
import logging
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO, format="%(levelname)s  %(message)s")
log = logging.getLogger("excel_report")

# Every header variation we have seen -> one standard name
COLUMN_MAP = {
    "date": "Date", "order date": "Date",
    "product": "Product", "item": "Product", "product name": "Product",
    "quantity": "Quantity", "qty": "Quantity",
    "unit price": "Unit Price", "price": "Unit Price",
    "sales rep": "Sales Rep", "salesman": "Sales Rep", "rep": "Sales Rep",
}
REQUIRED = ["Date", "Product", "Quantity", "Unit Price", "Sales Rep"]


def read_file(path):
    """Read one Excel or CSV file and tag every row with its source."""
    df = pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)
    df.columns = [COLUMN_MAP.get(str(c).strip().lower(), str(c).strip()) for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"{path.name}: missing columns {missing}")
    df = df[REQUIRED].copy()
    df["Branch"] = re.sub(r"[_\-]?branch$", "", path.stem, flags=re.I).replace("_", " ").title()
    return df


def to_number(value):
    """'18,500 EGP' -> 18500.0 ; keeps real numbers as they are."""
    if pd.isna(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = re.sub(r"[^\d.]", "", str(value))
    return float(cleaned) if cleaned else None


def clean(df):
    """Fix text, numbers, dates; drop empty and duplicate rows."""
    before = len(df)
    df = df.dropna(how="all", subset=REQUIRED)
    df["Product"] = df["Product"].astype(str).str.strip().str.title()
    df["Sales Rep"] = df["Sales Rep"].astype(str).str.strip().str.title()
    df["Quantity"] = df["Quantity"].apply(to_number)
    df["Unit Price"] = df["Unit Price"].apply(to_number)
    df["Date"] = df["Date"].apply(parse_date)
    df = df.dropna(subset=["Date", "Quantity", "Unit Price"])
    df = df.drop_duplicates()
    df["Total"] = df["Quantity"] * df["Unit Price"]
    df["Month"] = df["Date"].dt.to_period("M").astype(str)
    log.info("Cleaning: %d rows in -> %d clean rows (%d removed)", before, len(df), before - len(df))
    return df.sort_values("Date").reset_index(drop=True)


def parse_date(value):
    """Accept real dates, 'YYYY-MM-DD' and 'DD/MM/YYYY' text."""
    if isinstance(value, str) and "/" in value:
        return pd.to_datetime(value, dayfirst=True, errors="coerce")
    return pd.to_datetime(value, errors="coerce")


def build_report(df, output):
    """Write data, summary and pivot sheets, then style them and add a chart."""
    by_branch = df.pivot_table(index="Branch", values="Total", aggfunc="sum").sort_values("Total", ascending=False)
    by_product = df.pivot_table(index="Product", values=["Quantity", "Total"], aggfunc="sum").sort_values("Total", ascending=False)
    by_month = df.pivot_table(index="Month", columns="Branch", values="Total", aggfunc="sum", fill_value=0)
    by_rep = df.pivot_table(index="Sales Rep", values="Total", aggfunc="sum").sort_values("Total", ascending=False)

    summary = pd.DataFrame({
        "Metric": ["Total sales (EGP)", "Orders", "Units sold", "Average order (EGP)",
                   "Best branch", "Best product", "Top sales rep", "Period"],
        "Value": [round(df["Total"].sum()), len(df), int(df["Quantity"].sum()), round(df["Total"].mean()),
                  by_branch.index[0], by_product.index[0], by_rep.index[0],
                  f"{df['Date'].min():%d %b %Y} - {df['Date'].max():%d %b %Y}"],
    })

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        by_branch.to_excel(writer, sheet_name="By Branch")
        by_product.to_excel(writer, sheet_name="By Product")
        by_month.to_excel(writer, sheet_name="By Month")
        by_rep.to_excel(writer, sheet_name="By Sales Rep")
        df.assign(Date=df["Date"].dt.date).to_excel(writer, sheet_name="Clean Data", index=False)

    style_workbook(output, n_branches=len(by_branch))
    log.info("Report saved: %s", output)


def style_workbook(path, n_branches):
    wb = load_workbook(path)
    fill = PatternFill("solid", fgColor="1F4E78")
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 20
        ws.freeze_panes = "A2"
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, float):
                    cell.number_format = "#,##0"

    ws = wb["By Branch"]
    chart = BarChart()
    chart.title = "Sales by Branch (EGP)"
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=n_branches + 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n_branches + 1))
    chart.height, chart.width = 8, 14
    ws.add_chart(chart, "D2")
    wb.save(path)


def main():
    parser = argparse.ArgumentParser(description="Merge, clean and report Excel/CSV sales files")
    parser.add_argument("--input", default="input", help="folder with .xlsx / .xls / .csv files")
    parser.add_argument("--output", default="sales_report.xlsx", help="report file name")
    args = parser.parse_args()

    files = sorted(p for p in Path(args.input).iterdir() if p.suffix.lower() in {".xlsx", ".xls", ".csv"})
    if not files:
        raise SystemExit(f"No Excel/CSV files found in '{args.input}'")
    log.info("Found %d files: %s", len(files), ", ".join(f.name for f in files))

    data = pd.concat([read_file(f) for f in files], ignore_index=True)
    build_report(clean(data), args.output)


if __name__ == "__main__":
    main()
