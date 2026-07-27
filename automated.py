"""
Automated PDF Report Generator
================================
Reads data from a CSV or Excel file and automatically generates a
professional PDF report containing:
  - A title page / header with generation date
  - A summary section (row count, column stats, key metrics)
  - A data table (first N rows)
  - Auto-generated charts for numeric columns

Usage:
    python report_generator.py --input data.csv --output report.pdf
    python report_generator.py --input data.xlsx --output report.pdf --title "Sales Report"

Dependencies:
    pip install pandas matplotlib reportlab openpyxl xlrd
"""

import argparse
import os
from datetime import datetime

import pandas as pd
import matplotlib
matplotlib.use("Agg")  # no GUI backend needed
import matplotlib.pyplot as plt

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    Image, PageBreak
)


# --------------------------------------------------------------------------
# Data loading
# --------------------------------------------------------------------------

def load_data(input_path: str) -> pd.DataFrame:
    """Load a CSV or Excel file into a DataFrame."""
    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".csv":
        df = pd.read_csv(input_path)
    elif ext in (".xlsx", ".xls"):
        df = pd.read_excel(input_path)
    else:
        raise ValueError(f"Unsupported file type: {ext}. Use .csv, .xlsx, or .xls")
    return df


# --------------------------------------------------------------------------
# Chart generation
# --------------------------------------------------------------------------

def generate_charts(df: pd.DataFrame, output_dir: str) -> list:
    """Create chart images for numeric and categorical columns. Returns file paths."""
    chart_paths = []
    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    categorical_cols = df.select_dtypes(include=["object", "str"]).columns.tolist()

    # Bar chart: average of each numeric column
    if numeric_cols:
        plt.figure(figsize=(6.5, 3.5))
        means = df[numeric_cols].mean()
        means.plot(kind="bar", color="#4472C4")
        plt.title("Average Value by Numeric Column")
        plt.ylabel("Average")
        plt.tight_layout()
        path = os.path.join(output_dir, "chart_avg.png")
        plt.savefig(path, dpi=150)
        plt.close()
        chart_paths.append(path)

    # Line/trend chart for the first numeric column (if enough rows)
    if numeric_cols and len(df) > 1:
        plt.figure(figsize=(6.5, 3.5))
        plt.plot(df[numeric_cols[0]].values, color="#ED7D31", marker="o", markersize=3)
        plt.title(f"Trend: {numeric_cols[0]}")
        plt.xlabel("Row Index")
        plt.ylabel(numeric_cols[0])
        plt.tight_layout()
        path = os.path.join(output_dir, "chart_trend.png")
        plt.savefig(path, dpi=150)
        plt.close()
        chart_paths.append(path)

    # Pie chart for first categorical column (top 6 categories)
    if categorical_cols:
        col = categorical_cols[0]
        counts = df[col].value_counts().head(6)
        plt.figure(figsize=(5.5, 4))
        plt.pie(counts.values, labels=counts.index, autopct="%1.1f%%", startangle=90)
        plt.title(f"Distribution of {col}")
        plt.tight_layout()
        path = os.path.join(output_dir, "chart_pie.png")
        plt.savefig(path, dpi=150)
        plt.close()
        chart_paths.append(path)

    return chart_paths


# --------------------------------------------------------------------------
# PDF building
# --------------------------------------------------------------------------

def df_to_table(df: pd.DataFrame, max_rows: int = 15, max_cols: int = 8) -> Table:
    """Convert a DataFrame (subset) into a styled reportlab Table."""
    display_df = df.iloc[:max_rows, :max_cols].copy()
    display_df = display_df.astype(str)

    data = [list(display_df.columns)] + display_df.values.tolist()

    table = Table(data)
    table.repeatRows = 1
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F2F2")]),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return table


def build_summary_text(df: pd.DataFrame) -> list:
    """Build key summary bullet points about the dataset."""
    lines = []
    lines.append(f"Total rows: {len(df):,}")
    lines.append(f"Total columns: {len(df.columns)}")

    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    for col in numeric_cols[:5]:  # limit to first 5 numeric columns
        lines.append(
            f"{col} — min: {df[col].min():,.2f}, max: {df[col].max():,.2f}, "
            f"average: {df[col].mean():,.2f}"
        )

    missing = df.isnull().sum().sum()
    if missing:
        lines.append(f"Missing values detected: {missing}")

    return lines


def generate_pdf_report(input_path: str, output_path: str, title: str = "Automated Data Report"):
    df = load_data(input_path)
    work_dir = os.path.dirname(os.path.abspath(output_path)) or "."
    chart_paths = generate_charts(df, work_dir)

    doc = SimpleDocTemplate(
        output_path,
        pagesize=letter,
        topMargin=0.75 * inch,
        bottomMargin=0.75 * inch,
        leftMargin=0.6 * inch,
        rightMargin=0.6 * inch,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle", parent=styles["Title"], fontSize=22, spaceAfter=6
    )
    subtitle_style = ParagraphStyle(
        "Subtitle", parent=styles["Normal"], fontSize=10, textColor=colors.grey
    )
    heading_style = styles["Heading2"]
    body_style = styles["Normal"]

    story = []

    # --- Header ---
    story.append(Paragraph(title, title_style))
    story.append(Paragraph(
        f"Generated on {datetime.now().strftime('%B %d, %Y at %H:%M')}",
        subtitle_style
    ))
    story.append(Spacer(1, 20))

    # --- Summary section ---
    story.append(Paragraph("Summary", heading_style))
    story.append(Spacer(1, 6))
    for line in build_summary_text(df):
        story.append(Paragraph(f"• {line}", body_style))
    story.append(Spacer(1, 16))

    # --- Charts section ---
    if chart_paths:
        story.append(Paragraph("Charts", heading_style))
        story.append(Spacer(1, 6))
        for path in chart_paths:
            story.append(Image(path, width=6.3 * inch, height=3.4 * inch))
            story.append(Spacer(1, 10))
        story.append(PageBreak())

    # --- Data table section ---
    story.append(Paragraph("Data Table (preview)", heading_style))
    story.append(Spacer(1, 6))
    story.append(df_to_table(df))

    doc.build(story)

    # cleanup temp chart images
    for path in chart_paths:
        try:
            os.remove(path)
        except OSError:
            pass

    print(f"Report generated: {output_path}")


# --------------------------------------------------------------------------
# CLI entry point
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Generate an automated PDF report from CSV/Excel data.")
    parser.add_argument("--input", "-i", required=True, help="Path to input CSV or Excel file")
    parser.add_argument("--output", "-o", default="report.pdf", help="Path to output PDF file")
    parser.add_argument("--title", "-t", default="Automated Data Report", help="Report title")
    args = parser.parse_args()

    generate_pdf_report(args.input, args.output, args.title)


if __name__ == "__main__":
    main()