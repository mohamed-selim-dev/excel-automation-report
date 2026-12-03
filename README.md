# Excel Automation: Merge, Clean & Report

Turns a folder of messy Excel/CSV files into one clean, professional Excel report, in a single click.

A typical case: every branch (or employee, or supplier) sends its own sheet, each with different column names, date formats and mistakes. Someone spends hours every week copying, fixing and summarising them by hand. This script does it in seconds.

## What it does
- Reads **every `.xlsx` / `.xls` / `.csv` file** in a folder
- **Standardises column names** (`qty`, `Quantity`, `Qty` → `Quantity`)
- **Cleans the data**: trims spaces, fixes text case, converts `"18,500 EGP"` to numbers, understands `DD/MM/YYYY` and ISO dates, removes empty rows and duplicates
- Merges everything and tags each row with its source branch
- Builds a **ready-to-send report**:

| Sheet | Content |
|---|---|
| Summary | Total sales, orders, units, average order, best branch / product / sales rep, period |
| By Branch | Sales per branch + bar chart |
| By Product | Units and sales per product |
| By Month | Monthly sales per branch |
| By Sales Rep | Ranking of sales reps |
| Clean Data | The full cleaned, merged dataset |

## Demo
`generate_sample_data.py` creates 3 deliberately messy branch files (different headers, extra spaces, text prices, mixed dates, duplicates, empty rows).

Result on the demo data: **159 raw rows → 154 clean rows**, total sales **EGP 2,747,800**, best branch **Cairo**, best product **Laptop**.

## How to run
```bash
pip install -r requirements.txt
python generate_sample_data.py      # optional: creates demo files in ./input
python excel_report.py              # reads ./input → sales_report.xlsx
python excel_report.py --input "D:/monthly files" --output november.xlsx
```
On Windows you can also double-click `run_demo.bat`.

## Tech
Python · pandas · openpyxl

## Need something similar?
I automate repetitive Excel work: merging files, cleaning data, monthly reports, invoices and dashboards, so your team gets the result in seconds instead of hours.
