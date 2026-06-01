"""
Excel / CSV Cleanup Automation Demo
====================================
A Python script that reads messy data files, cleans them,
and outputs a polished, analysis-ready Excel workbook.

Features:
- Read CSV or Excel input
- Strip whitespace, fix encoding, normalize column names
- Fill missing values with sensible defaults
- Remove duplicate rows
- Convert date columns to standard format
- Standardize numeric columns (strip currency symbols, commas)
- Output clean .xlsx with auto-adjusted column widths
- Generate a summary report sheet

Usage:
    python cleanup.py input.csv -o output.xlsx
    python cleanup.py messy_data.xlsx -o clean_data.xlsx
"""

import argparse
import re
import sys
from pathlib import Path
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment


def clean_column_name(name: str) -> str:
    """Normalize column names: strip whitespace, lowercase, replace spaces with underscores."""
    return re.sub(r"[^a-z0-9_]", "_", str(name).strip().lower()).strip("_")


def parse_date(value):
    """Try to parse a date string into a standard YYYY-MM-DD format."""
    if pd.isna(value):
        return None

    date_formats = [
        "%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%Y/%m/%d",
        "%d-%b-%Y", "%b %d, %Y", "%d.%m.%Y", "%m-%d-%Y",
        "%Y%m%d",
    ]

    s = str(value).strip()
    for fmt in date_formats:
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue

    # If pandas can parse it, use that
    try:
        return pd.to_datetime(s).strftime("%Y-%m-%d")
    except Exception:
        pass

    return s  # return original if unparseable


def clean_currency(value):
    """Strip currency symbols and commas, convert to float."""
    if pd.isna(value):
        return None
    s = str(value).strip()
    # Remove common currency symbols and thousand separators
    s = re.sub(r"[$€£¥\s]", "", s)
    s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return value


def load_file(filepath: str) -> pd.DataFrame:
    """Load CSV or Excel file into a DataFrame."""
    path = Path(filepath)
    if path.suffix.lower() == ".csv":
        return pd.read_csv(filepath, encoding="utf-8", encoding_errors="replace")
    elif path.suffix.lower() in (".xlsx", ".xls"):
        return pd.read_excel(filepath)
    else:
        raise ValueError(f"Unsupported file format: {path.suffix}")


def clean_dataframe(df: pd.DataFrame, date_columns: list = None, currency_columns: list = None) -> pd.DataFrame:
    """Apply all cleaning steps to the DataFrame."""
    df = df.copy()

    # 1. Normalize column names
    df.columns = [clean_column_name(c) for c in df.columns]

    # 2. Strip whitespace from all string cells
    for col in df.columns:
        if df[col].dtype == "object":
            df[col] = df[col].astype(str).str.strip()
            # Replace empty strings and common nulls with NaN
            df[col] = df[col].replace(["", "null", "NULL", "N/A", "n/a", "NA", "-", "None"], pd.NA)

    # 3. Remove fully duplicate rows
    before = len(df)
    df = df.drop_duplicates()
    duplicates_removed = before - len(df)

    # 4. Parse date columns
    if date_columns is None:
        # Auto-detect columns that look like dates
        date_columns = [c for c in df.columns if "date" in c.lower() or "time" in c.lower()]
    for col in date_columns:
        if col in df.columns:
            df[col] = df[col].apply(parse_date)

    # 5. Clean currency columns
    if currency_columns is None:
        currency_columns = [c for c in df.columns if any(kw in c.lower() for kw in ["price", "cost", "amount", "revenue", "salary", "fee", "total"])]
    for col in currency_columns:
        if col in df.columns:
            df[col] = df[col].apply(clean_currency)

    # 6. Fill remaining NaN with "N/A" for text, 0 for numbers
    for col in df.columns:
        if df[col].dtype in ("float64", "int64"):
            df[col] = df[col].fillna(0)
        else:
            df[col] = df[col].fillna("N/A")

    df.attrs["duplicates_removed"] = duplicates_removed
    return df


def write_excel(df: pd.DataFrame, output_path: str):
    """Write cleaned DataFrame to a formatted Excel workbook with summary sheet."""
    wb = Workbook()

    # --- Data sheet ---
    ws_data = wb.active
    ws_data.title = "Cleaned Data"

    # Header styling
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")

    # Write headers
    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws_data.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # Write data rows
    for row_idx, row in enumerate(df.itertuples(index=False), 2):
        for col_idx, value in enumerate(row, 1):
            ws_data.cell(row=row_idx, column=col_idx, value=value)

    # Auto-fit column widths
    for col_idx in range(1, len(df.columns) + 1):
        max_len = max(
            df.iloc[:, col_idx - 1].astype(str).str.len().max(),
            len(df.columns[col_idx - 1]),
        )
        ws_data.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 3, 40)

    # Freeze header row
    ws_data.freeze_panes = "A2"

    # --- Summary sheet ---
    ws_summary = wb.create_sheet("Summary")
    summary_data = [
        ("Report Generated", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Total Rows", len(df)),
        ("Total Columns", len(df.columns)),
        ("Duplicates Removed", df.attrs.get("duplicates_removed", "N/A")),
        ("", ""),
        ("Columns:", ""),
    ]
    summary_data.extend((f"  {col}", str(df[col].dtype)) for col in df.columns)

    title_font = Font(bold=True, size=13, color="2F5496")
    ws_summary.cell(row=1, column=1, value="Data Cleaning Summary").font = title_font

    for row_idx, (label, value) in enumerate(summary_data, 3):
        ws_summary.cell(row=row_idx, column=1, value=label).font = Font(bold=True)
        ws_summary.cell(row=row_idx, column=2, value=value)

    ws_summary.column_dimensions["A"].width = 25
    ws_summary.column_dimensions["B"].width = 30

    wb.save(output_path)
    print(f"✓ Cleaned data written to: {output_path}")
    print(f"  Rows: {len(df)} | Columns: {len(df.columns)}")


def main():
    parser = argparse.ArgumentParser(description="Clean messy CSV/Excel data and output a formatted workbook.")
    parser.add_argument("input", help="Input file (.csv, .xlsx, .xls)")
    parser.add_argument("-o", "--output", default=None, help="Output .xlsx path (default: input_cleaned.xlsx)")
    parser.add_argument("--date-cols", nargs="*", help="Column names to parse as dates (auto-detected if omitted)")
    parser.add_argument("--currency-cols", nargs="*", help="Column names to clean as currency (auto-detected if omitted)")

    args = parser.parse_args()

    output = args.output or str(Path(args.input).stem) + "_cleaned.xlsx"

    print(f"Loading: {args.input}")
    df = load_file(args.input)
    print(f"  {len(df)} rows, {len(df.columns)} columns loaded")

    df = clean_dataframe(df, date_columns=args.date_cols, currency_columns=args.currency_cols)

    write_excel(df, output)


if __name__ == "__main__":
    main()
