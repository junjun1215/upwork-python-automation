# Web Scraping & Data Extraction Demo

A Python script that extracts structured data from public web pages — links, tables, metadata, and email addresses — and exports to CSV or JSON.

## Features

- Respects robots.txt before scraping
- Extracts:
  - All links (with text, URL, internal/external flag)
  - HTML tables as structured data
  - Page metadata (title, description, OG tags)
  - Email addresses from page text
- Exports to CSV or JSON
- Configurable extraction mode (links only, tables only, etc.)

## Quick Start

```bash
pip install requests beautifulsoup4 lxml

# Extract all data from a page
python scraper.py --url "https://books.toscrape.com" --export results.json

# Extract only links
python scraper.py --url "https://example.com" --mode links --export links.csv

# Extract tables
python scraper.py --url "https://example.com" --mode tables --export data.csv
```

## Example Output

```json
{
  "meta": {
    "title": "Example Page",
    "description": "A sample page for demonstration",
    "og_title": "Example",
    "og_description": ""
  },
  "links": [
    {"text": "Home", "url": "https://example.com/", "is_external": false},
    {"text": "About", "url": "https://example.com/about", "is_external": false}
  ],
  "emails": ["contact@example.com"],
  "tables": []
}
```

## Requirements

- Python 3.8+
- requests
- beautifulsoup4
- lxml (recommended for faster parsing)
