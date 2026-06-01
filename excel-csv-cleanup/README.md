# Excel / CSV Cleanup Automation

A Python script that takes messy spreadsheet data (CSV or Excel) and outputs a clean, formatted Excel workbook — stripping whitespace, normalizing dates and currency, removing duplicates, and adding a summary sheet.

## Features

- Reads CSV and Excel (.xlsx, .xls) files
- Normalizes column names
- Strips whitespace from all text cells
- Auto-detects and parses date columns
- Cleans currency values (strip symbols, commas)
- Removes duplicate rows
- Outputs formatted .xlsx with:
  - Styled header row + auto-fit columns
  - Frozen header for easy scrolling
  - Summary sheet with stats

## Quick Start

```bash
pip install pandas openpyxl

python cleanup.py sample_data.csv -o cleaned.xlsx
python cleanup.py messy_data.xlsx -o clean_data.xlsx
```

## Example

**Input** (`sample_data.csv`):
- Duplicate rows
- Mixed date formats (01/15/2024, 2024/03/22, March 5 2024)
- Currency with symbols ($1,250.50, £ 3,400.00)
- Missing values, null strings, inconsistent whitespace

**Output** (`sample_cleaned.xlsx`):
- Deduplicated clean data
- All dates in YYYY-MM-DD
- All currency as plain floats
- Missing values filled with "N/A" or 0
- Summary sheet with row/column stats

## Requirements

- Python 3.8+
- pandas
- openpyxl
