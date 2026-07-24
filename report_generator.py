"""
Automated Data Report Generator
--------------------------------
Reads raw transaction data (CSV), cleans/aggregates it with Pandas,
generates visual charts with Matplotlib, and automatically produces:
  1. A polished PDF report (charts + summary tables)
  2. A multi-sheet Excel workbook (raw data + pivot summaries)

This is designed to plug into any tabular dataset (sales, orders,
expenses, attendance, etc.) — just point INPUT_CSV at a new file and
update COLUMN_MAP if your column names differ.

Usage:
    python report_generator.py --input canteen_orders.csv --output_dir reports/

Author: Ashwikka Reddy Nareddy
"""

import argparse
import os
from datetime import datetime

import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Image, Table, TableStyle, PageBreak
)


# ----------------------------------------------------------------------
# 1. DATA LOADING & CLEANING
# ----------------------------------------------------------------------

def load_and_clean(input_csv: str) -> pd.DataFrame:
    """Load raw CSV and apply standard cleaning steps."""
    df = pd.read_csv(input_csv)

    # Parse dates
    df["date"] = pd.to_datetime(df["date"], errors="coerce")

    # Drop rows with missing critical fields
    df = df.dropna(subset=["date", "item", "quantity", "unit_price"])

    # Remove duplicate order rows, if any
    df = df.drop_duplicates(subset=["order_id"])

    # Recompute total to guard against bad data
    df["total"] = df["quantity"] * df["unit_price"]

    # Basic sanity filters
    df = df[(df["quantity"] > 0) & (df["unit_price"] > 0)]

    return df.reset_index(drop=True)


# ----------------------------------------------------------------------
# 2. AGGREGATION / ANALYSIS
# ----------------------------------------------------------------------

def build_summaries(df: pd.DataFrame) -> dict:
    """Compute all the summary tables the report needs."""
    summaries = {}

    summaries["total_revenue"] = df["total"].sum()
    summaries["total_orders"] = df["order_id"].nunique()
    summaries["avg_order_value"] = df["total"].sum() / max(df["order_id"].nunique(), 1)
    summaries["date_range"] = (df["date"].min().date(), df["date"].max().date())

    # Daily revenue trend
    daily = df.groupby(df["date"].dt.date)["total"].sum().reset_index()
    daily.columns = ["date", "revenue"]
    summaries["daily_revenue"] = daily

    # Top items by revenue
    top_items = (
        df.groupby("item")["total"]
        .sum()
        .sort_values(ascending=False)
        .reset_index()
    )
    summaries["top_items"] = top_items

    # Revenue by category
    if "category" in df.columns:
        by_category = df.groupby("category")["total"].sum().sort_values(ascending=False)
        summaries["by_category"] = by_category

    # Payment method split
    if "payment_method" in df.columns:
        by_payment = df.groupby("payment_method")["total"].sum().sort_values(ascending=False)
        summaries["by_payment"] = by_payment

    return summaries


# ----------------------------------------------------------------------
# 3. CHART GENERATION
# ----------------------------------------------------------------------

def make_charts(summaries: dict, chart_dir: str) -> dict:
    """Create chart images and return their file paths."""
    os.makedirs(chart_dir, exist_ok=True)
    paths = {}

    plt.rcParams.update({"font.size": 10})

    # --- Daily revenue trend (line chart) ---
    daily = summaries["daily_revenue"]
    fig, ax = plt.subplots(figsize=(7, 3.2))
    ax.plot(daily["date"], daily["revenue"], marker="o", linewidth=1.5, color="#2E5EAA")
    ax.set_title("Daily Revenue Trend")
    ax.set_ylabel("Revenue (Rs.)")
    ax.yaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))
    fig.autofmt_xdate(rotation=45)
    fig.tight_layout()
    path = os.path.join(chart_dir, "daily_revenue.png")
    fig.savefig(path, dpi=150)
    plt.close(fig)
    paths["daily_revenue"] = path

    # --- Top items (horizontal bar chart) ---
    top = summaries["top_items"].head(8).iloc[::-1]
    fig, ax = plt.subplots(figsize=(7, 3.5))
    ax.barh(top["item"], top["total"], color="#4C9A6D")
    ax.set_title("Top Items by Revenue")
    ax.set_xlabel("Revenue (Rs.)")
    fig.tight_layout()
    path = os.path.join(chart_dir, "top_items.png")
    fig.savefig(path, dpi=150)
    plt.close(fig)
    paths["top_items"] = path

    # --- Revenue by category (pie chart) ---
    if "by_category" in summaries:
        cat = summaries["by_category"]
        fig, ax = plt.subplots(figsize=(5, 4))
        ax.pie(cat.values, labels=cat.index, autopct="%1.1f%%", startangle=90)
        ax.set_title("Revenue Share by Category")
        fig.tight_layout()
        path = os.path.join(chart_dir, "by_category.png")
        fig.savefig(path, dpi=150)
        plt.close(fig)
        paths["by_category"] = path

    # --- Payment method split (bar chart) ---
    if "by_payment" in summaries:
        pay = summaries["by_payment"]
        fig, ax = plt.subplots(figsize=(6, 3))
        ax.bar(pay.index, pay.values, color="#C9782C")
        ax.set_title("Revenue by Payment Method")
        ax.set_ylabel("Revenue (Rs.)")
        fig.tight_layout()
        path = os.path.join(chart_dir, "by_payment.png")
        fig.savefig(path, dpi=150)
        plt.close(fig)
        paths["by_payment"] = path

    return paths


# ----------------------------------------------------------------------
# 4. PDF REPORT
# ----------------------------------------------------------------------

def build_pdf_report(summaries: dict, chart_paths: dict, output_path: str):
    doc = SimpleDocTemplate(
        output_path, pagesize=letter,
        topMargin=0.6 * inch, bottomMargin=0.6 * inch,
        leftMargin=0.6 * inch, rightMargin=0.6 * inch,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleStyle", parent=styles["Title"], fontSize=20, spaceAfter=6
    )
    subtitle_style = ParagraphStyle(
        "SubtitleStyle", parent=styles["Normal"], fontSize=10,
        textColor=colors.grey, spaceAfter=16
    )
    heading_style = ParagraphStyle(
        "HeadingStyle", parent=styles["Heading2"], spaceBefore=14, spaceAfter=8
    )

    story = []

    # --- Title block ---
    story.append(Paragraph("Automated Sales Report", title_style))
    date_range = summaries["date_range"]
    story.append(Paragraph(
        f"Period: {date_range[0]} to {date_range[1]} &nbsp;|&nbsp; "
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
        subtitle_style
    ))

    # --- KPI summary table ---
    kpi_data = [
        ["Total Revenue", f"Rs. {summaries['total_revenue']:,.0f}"],
        ["Total Orders", f"{summaries['total_orders']:,}"],
        ["Average Order Value", f"Rs. {summaries['avg_order_value']:,.2f}"],
    ]
    kpi_table = Table(kpi_data, colWidths=[2.5 * inch, 2.5 * inch])
    kpi_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF1FB")),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor("#1F2937")),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (1, 0), (1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), 11),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
    ]))
    story.append(kpi_table)

    # --- Charts ---
    story.append(Paragraph("Daily Revenue Trend", heading_style))
    story.append(Image(chart_paths["daily_revenue"], width=6.3 * inch, height=2.85 * inch))

    story.append(Paragraph("Top Items by Revenue", heading_style))
    story.append(Image(chart_paths["top_items"], width=6.3 * inch, height=3.15 * inch))

    story.append(PageBreak())

    if "by_category" in chart_paths:
        story.append(Paragraph("Revenue Share by Category", heading_style))
        story.append(Image(chart_paths["by_category"], width=4.3 * inch, height=3.4 * inch))

    if "by_payment" in chart_paths:
        story.append(Paragraph("Revenue by Payment Method", heading_style))
        story.append(Image(chart_paths["by_payment"], width=5.3 * inch, height=2.6 * inch))

    # --- Top items table ---
    story.append(Paragraph("Top 10 Items — Detail", heading_style))
    top10 = summaries["top_items"].head(10)
    table_data = [["Item", "Revenue (Rs.)"]] + [
        [row["item"], f"{row['total']:,.0f}"] for _, row in top10.iterrows()
    ]
    detail_table = Table(table_data, colWidths=[3.5 * inch, 2 * inch])
    detail_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2E5EAA")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F3F6FB")]),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(detail_table)

    doc.build(story)


# ----------------------------------------------------------------------
# 5. EXCEL WORKBOOK
# ----------------------------------------------------------------------

def build_excel_report(df: pd.DataFrame, summaries: dict, output_path: str):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Raw Data", index=False)
        summaries["daily_revenue"].to_excel(writer, sheet_name="Daily Revenue", index=False)
        summaries["top_items"].to_excel(writer, sheet_name="Top Items", index=False)
        if "by_category" in summaries:
            summaries["by_category"].reset_index().to_excel(
                writer, sheet_name="By Category", index=False
            )
        if "by_payment" in summaries:
            summaries["by_payment"].reset_index().to_excel(
                writer, sheet_name="By Payment Method", index=False
            )


# ----------------------------------------------------------------------
# 6. MAIN / CLI ENTRY POINT
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Automated Data Report Generator")
    parser.add_argument("--input", default="canteen_orders.csv", help="Path to input CSV")
    parser.add_argument("--output_dir", default="reports", help="Directory for generated reports")
    args = parser.parse_args()

    os.makedirs(args.output_dir, exist_ok=True)
    chart_dir = os.path.join(args.output_dir, "_charts")

    print(f"[1/5] Loading and cleaning data from {args.input} ...")
    df = load_and_clean(args.input)
    print(f"      -> {len(df)} clean rows, {df['order_id'].nunique()} unique orders")

    print("[2/5] Building summary aggregations ...")
    summaries = build_summaries(df)

    print("[3/5] Generating charts ...")
    chart_paths = make_charts(summaries, chart_dir)

    pdf_path = os.path.join(args.output_dir, "sales_report.pdf")
    print(f"[4/5] Building PDF report -> {pdf_path}")
    build_pdf_report(summaries, chart_paths, pdf_path)

    excel_path = os.path.join(args.output_dir, "sales_report.xlsx")
    print(f"[5/5] Building Excel workbook -> {excel_path}")
    build_excel_report(df, summaries, excel_path)

    print("\nDone. Reports generated:")
    print(f"  - {pdf_path}")
    print(f"  - {excel_path}")


if __name__ == "__main__":
    main()
