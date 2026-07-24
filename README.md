# Automated Sales Report Generator

A Python automation tool that turns raw transaction data into a polished,
ready-to-share report — with zero manual work.

## What it does

Given a CSV of transactions (orders, sales, expenses, etc.), the script:

1. **Cleans the data** — parses dates, drops bad/duplicate rows, recomputes totals
2. **Aggregates it** — daily revenue trend, top-selling items, revenue by category, revenue by payment method
3. **Generates charts** — line, bar, and pie charts with Matplotlib
4. **Auto-produces two deliverables**:
   - `sales_report.pdf` — a formatted report with KPIs, charts, and tables
   - `sales_report.xlsx` — a multi-sheet Excel workbook with raw + summarized data

No manual copy-pasting into Excel, no manually building charts — run one command
and get a shareable report.

## Why I built this

I wanted a real, working example of **data science automation with Python** —
something that takes a repetitive manual task (building a sales/expense report)
and turns it into a one-command pipeline using Pandas, Matplotlib, and ReportLab.
It's built to plug into any CSV with a similar shape, including data from my
SmartCanteen project.

## Tech stack

- **Pandas** — data cleaning and aggregation
- **Matplotlib** — chart generation
- **ReportLab** — PDF report generation
- **openpyxl** — Excel workbook generation

## Usage

```bash
pip install pandas matplotlib reportlab openpyxl

python report_generator.py --input canteen_orders.csv --output_dir reports/
```

Output:
```
reports/
  sales_report.pdf
  sales_report.xlsx
  _charts/            (intermediate chart images used in the PDF)
```

## Using it with your own data

The script expects columns: `order_id, date, item, category, quantity, unit_price, total, payment_method`.
Point `--input` at your own CSV with the same structure (or tweak the column
names in `load_and_clean()`), and the same pipeline will clean, analyze, and
report on it automatically.

## Sample data

`canteen_orders.csv` included in this repo is synthetic sample data (30 days,
~3,300 orders) generated to demonstrate the pipeline end-to-end.
