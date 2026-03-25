# business-docs-generator

Python scripts for generating professional business documents (Word, Excel, PDF, PowerPoint) from data and templates.

## Structure

```
business-docs-generator/
├── src/
│   ├── word/         # Generate .docx reports, letters, memos
│   ├── excel/        # Generate formatted .xlsx workbooks
│   ├── pdf/          # Generate or merge PDFs
│   └── pptx/         # Generate PowerPoint decks
├── templates/        # Base .docx/.xlsx/.pptx template files
├── data/             # Input data (CSV, JSON, SQL query results)
├── output/           # Generated documents land here
├── config/           # Settings (paths, branding, DB connection)
└── tests/            # Unit tests
```

## Setup

```bash
pip install -r requirements.txt
cp config/config.example.yaml config/config.yaml
```

## Examples

```bash
# Generate a Word report from a CSV
python src/word/generate_report.py --data data/monthly_data.csv --output output/report.docx

# Generate a formatted Excel workbook
python src/excel/generate_workbook.py --data data/sales.csv --output output/sales_report.xlsx

# Merge multiple PDFs
python src/pdf/merge_pdfs.py --folder output/pdfs --output output/combined.pdf
```
