"""
Public Website Data Extraction Demo
====================================
Extract structured data from public websites and export to CSV/Excel.

This script demonstrates a real-world scraping pattern:
1. Fetch page content
2. Parse with BeautifulSoup
3. Extract structured fields
4. Export to CSV / Excel

Usage:
    python scraper.py --url "https://example.com/listings" --export results.csv
    python scraper.py --url "https://example.com/listings" --export results.xlsx

Note: Always respect robots.txt and the website's terms of service.
This is a demonstration of technique, not a tool for unauthorized scraping.
"""

import argparse
import csv
import json
import re
import sys
import time
from pathlib import Path
from urllib.robotparser import RobotFileParser
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup


HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; DataCollectionBot/1.0; +https://example.com/bot)",
    "Accept": "text/html,application/xhtml+xml",
}


def can_fetch(url: str, user_agent: str = None) -> bool:
    """Check robots.txt before scraping. Always returns True if check fails gracefully."""
    parsed = urlparse(url)
    robots_url = f"{parsed.scheme}://{parsed.netloc}/robots.txt"
    try:
        rp = RobotFileParser()
        rp.set_url(robots_url)
        rp.read()
        agent = user_agent or HEADERS["User-Agent"].split("/")[0]
        return rp.can_fetch(agent, url)
    except Exception:
        return True  # Fail open if robots.txt is unreachable


def fetch_page(url: str, timeout: int = 15) -> BeautifulSoup:
    """Fetch a page and return parsed BeautifulSoup object."""
    if not can_fetch(url):
        print(f"⚠ Blocked by robots.txt: {url}")
        sys.exit(1)

    resp = requests.get(url, headers=HEADERS, timeout=timeout)
    resp.raise_for_status()

    # Detect encoding
    resp.encoding = resp.apparent_encoding or resp.encoding
    return BeautifulSoup(resp.text, "html.parser")


def extract_links(soup: BeautifulSoup, base_url: str, selector: str = "a") -> list[dict]:
    """Extract all links from the page with text and href."""
    results = []
    for tag in soup.select(selector):
        href = tag.get("href")
        if href:
            full_url = urljoin(base_url, href)
            results.append({
                "text": tag.get_text(strip=True),
                "url": full_url,
                "is_external": urlparse(full_url).netloc != urlparse(base_url).netloc,
            })
    return results


def extract_tables(soup: BeautifulSoup) -> list[dict]:
    """Extract all HTML tables from the page as list of dicts."""
    tables = []
    for table in soup.find_all("table"):
        headers = [th.get_text(strip=True) for th in table.find_all("th")]
        rows = []
        for tr in table.find_all("tr"):
            cells = [td.get_text(strip=True) for td in tr.find_all("td")]
            if cells:
                if headers and len(cells) == len(headers):
                    rows.append(dict(zip(headers, cells)))
                else:
                    rows.append({f"col_{i}": c for i, c in enumerate(cells)})
        if rows:
            tables.append({"headers": headers, "rows": rows, "row_count": len(rows)})
    return tables


def extract_emails(soup: BeautifulSoup) -> list[str]:
    """Extract email addresses from page text."""
    text = soup.get_text()
    return list(set(re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", text)))


def extract_meta(soup: BeautifulSoup) -> dict:
    """Extract page metadata: title, description, OG tags."""
    meta = {
        "title": soup.title.string.strip() if soup.title else "",
        "description": "",
        "og_title": "",
        "og_description": "",
    }

    for tag in soup.find_all("meta"):
        name = tag.get("name", "").lower()
        prop = tag.get("property", "").lower()
        content = tag.get("content", "")

        if name == "description":
            meta["description"] = content
        elif prop == "og:title":
            meta["og_title"] = content
        elif prop == "og:description":
            meta["og_description"] = content

    return meta


def export_csv(data: list[dict], filepath: str):
    """Export list of dicts to CSV."""
    if not data:
        print("No data to export.")
        return

    keys = data[0].keys()
    with open(filepath, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=keys)
        writer.writeheader()
        writer.writerows(data)
    print(f"✓ Exported {len(data)} rows to: {filepath}")


def export_json(data, filepath: str):
    """Export data to JSON."""
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False, default=str)
    print(f"✓ Exported to: {filepath}")


def main():
    parser = argparse.ArgumentParser(description="Extract structured data from public web pages.")
    parser.add_argument("--url", required=True, help="Target URL to scrape")
    parser.add_argument("--mode", choices=["links", "tables", "meta", "emails", "all"], default="all",
                        help="What to extract (default: all)")
    parser.add_argument("--export", default=None, help="Export path (.csv or .json)")
    parser.add_argument("--delay", type=float, default=1.0, help="Delay between requests in seconds")

    args = parser.parse_args()

    print(f"Fetching: {args.url}")
    soup = fetch_page(args.url)
    print(f"  Title: {soup.title.string.strip() if soup.title else 'N/A'}")

    results = {}

    if args.mode in ("meta", "all"):
        results["meta"] = extract_meta(soup)
        print(f"  Meta extracted: {results['meta']['title'][:60]}...")

    if args.mode in ("links", "all"):
        results["links"] = extract_links(soup, args.url)
        print(f"  Links found: {len(results['links'])}")

    if args.mode in ("tables", "all"):
        results["tables"] = extract_tables(soup)
        print(f"  Tables found: {len(results['tables'])}")

    if args.mode in ("emails", "all"):
        results["emails"] = extract_emails(soup)
        print(f"  Emails found: {len(results['emails'])}")

    # Export
    if args.export:
        ext = Path(args.export).suffix.lower()
        if ext == ".csv":
            # Export links as CSV (flattest structure)
            if "links" in results and results["links"]:
                export_csv(results["links"], args.export)
            elif "tables" in results:
                for i, table in enumerate(results["tables"]):
                    export_csv(table["rows"], args.export.replace(".csv", f"_table_{i+1}.csv"))
        elif ext == ".json":
            export_json(results, args.export)
        else:
            export_json(results, args.export + ".json")

    print("\nDone.")


if __name__ == "__main__":
    main()
