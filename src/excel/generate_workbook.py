"""
generate_workbook.py
Generate a formatted Excel workbook from a CSV, with auto-formatted tables, summary stats, and a chart.

Usage:
    python generate_workbook.py --data data/sales.csv --output output/sales_report.xlsx
"""

import argparse
from pathlib import Path
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference


TMC_BLUE = "1F4E79"
TMC_LIGHT = "D6E4F0"


def apply_header_style(ws, row=1):
    for cell in ws[row]:
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.fill = PatternFill(start_color=TMC_BLUE, end_color=TMC_BLUE, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")


def auto_column_width(ws, df):
    for i, col in enumerate(df.columns, 1):
        max_len = max(len(str(col)), df[col].astype(str).str.len().max())
        ws.column_dimensions[get_column_letter(i)].width = min(max_len + 4, 50)


def generate_workbook(data_path: str, output_path: str):
    df = pd.read_csv(data_path)
    wb = Workbook()

    # --- Data Sheet ---
    ws_data = wb.active
    ws_data.title = "Data"

    # Write headers + data
    headers = list(df.columns)
    ws_data.append(headers)
    for _, row in df.iterrows():
        ws_data.append(list(row))

    apply_header_style(ws_data)
    auto_column_width(ws_data, df)

    # Freeze header row
    ws_data.freeze_panes = "A2"

    # --- Summary Sheet ---
    ws_summary = wb.create_sheet("Summary")
    ws_summary.append(["Metric", "Value"])
    apply_header_style(ws_summary)

    ws_summary.append(["Report Date", datetime.now().strftime("%Y-%m-%d")])
    ws_summary.append(["Total Rows", len(df)])
    ws_summary.append(["Total Columns", len(df.columns)])

    num_cols = df.select_dtypes(include="number").columns
    for col in num_cols:
        ws_summary.append([f"Sum: {col}", df[col].sum()])
        ws_summary.append([f"Avg: {col}", round(df[col].mean(), 2)])

    ws_summary.column_dimensions["A"].width = 25
    ws_summary.column_dimensions["B"].width = 20

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Workbook saved: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate a formatted Excel workbook from CSV")
    parser.add_argument("--data", required=True, help="Path to input CSV file")
    parser.add_argument("--output", required=True, help="Output .xlsx path")
    args = parser.parse_args()

    generate_workbook(args.data, args.output)
