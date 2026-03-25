"""
generate_report.py
Generate a Word document report from a CSV data file.

Usage:
    python generate_report.py --data data/monthly_data.csv --output output/report.docx
    python generate_report.py --data data/monthly_data.csv --template templates/word/base_report.docx --output output/report.docx
"""

import argparse
from pathlib import Path
from datetime import datetime

import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH


def add_heading(doc, text, level=1, color=None):
    p = doc.add_heading(text, level=level)
    if color:
        for run in p.runs:
            run.font.color.rgb = RGBColor(*color)
    return p


def add_dataframe_table(doc, df: pd.DataFrame):
    """Add a styled table from a DataFrame."""
    table = doc.add_table(rows=1, cols=len(df.columns))
    table.style = "Table Grid"

    # Header row
    hdr = table.rows[0].cells
    for i, col in enumerate(df.columns):
        hdr[i].text = str(col)
        for para in hdr[i].paragraphs:
            for run in para.runs:
                run.bold = True

    # Data rows
    for _, row in df.iterrows():
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)


def generate_report(data_path: str, output_path: str, template_path: str = None, title: str = None):
    df = pd.read_csv(data_path)
    doc = Document(template_path) if template_path and Path(template_path).exists() else Document()

    # Title
    report_title = title or Path(data_path).stem.replace("_", " ").title()
    add_heading(doc, report_title, level=1)

    doc.add_paragraph(f"Generated: {datetime.now().strftime('%B %d, %Y %I:%M %p')}")
    doc.add_paragraph()

    # Summary
    add_heading(doc, "Summary", level=2)
    doc.add_paragraph(f"Total records: {len(df):,}")
    doc.add_paragraph(f"Columns: {', '.join(df.columns)}")
    doc.add_paragraph()

    # Data table
    add_heading(doc, "Data", level=2)
    add_dataframe_table(doc, df)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    print(f"Report saved: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate a Word report from CSV")
    parser.add_argument("--data", required=True, help="Path to input CSV file")
    parser.add_argument("--output", required=True, help="Output .docx path")
    parser.add_argument("--template", default=None, help="Optional base .docx template")
    parser.add_argument("--title", default=None, help="Report title")
    args = parser.parse_args()

    generate_report(args.data, args.output, args.template, args.title)
