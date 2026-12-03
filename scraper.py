"""
Web Scraper -> Excel
--------------------
Scrapes product data (title, price, rating, stock, link) from
https://books.toscrape.com (a public sandbox site made for scraping practice)
and exports a clean, formatted Excel report.

Usage:
    python scraper.py                 # scrape all pages
    python scraper.py --pages 3       # scrape the first 3 pages only
    python scraper.py --output my.xlsx
"""

import argparse
import logging
import time
from datetime import datetime
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_URL = "https://books.toscrape.com/"
HEADERS = {"User-Agent": "Mozilla/5.0 (portfolio scraper; educational use)"}
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(message)s")
log = logging.getLogger("scraper")


def fetch(url, session, retries=3, delay=1.0):
    """Download a page, retrying a few times if the connection fails."""
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, headers=HEADERS, timeout=15)
            response.raise_for_status()
            response.encoding = "utf-8"
            return response.text
        except requests.RequestException as error:
            log.warning("Attempt %d/%d failed for %s: %s", attempt, retries, url, error)
            time.sleep(delay * attempt)
    raise RuntimeError(f"Could not download {url}")


def parse_page(html, page_url):
    """Extract every product on one listing page, plus the next page's URL."""
    soup = BeautifulSoup(html, "html.parser")
    products = []

    for card in soup.select("article.product_pod"):
        link = card.select_one("h3 a")
        price_text = card.select_one("p.price_color").get_text(strip=True)
        rating_tag = card.select_one("p.star-rating")
        rating_word = [c for c in rating_tag["class"] if c != "star-rating"][0]
        stock_text = card.select_one("p.instock.availability").get_text(strip=True)

        products.append({
            "Title": link["title"],
            "Price (GBP)": float(price_text.replace("£", "").replace("Â", "")),
            "Rating (1-5)": RATINGS.get(rating_word, 0),
            "In Stock": "Yes" if "In stock" in stock_text else "No",
            "Link": urljoin(page_url, link["href"]),
        })

    next_link = soup.select_one("li.next a")
    next_url = urljoin(page_url, next_link["href"]) if next_link else None
    return products, next_url


def scrape(max_pages=None, delay=0.5):
    """Walk through the listing pages and collect all products."""
    session = requests.Session()
    url = urljoin(BASE_URL, "catalogue/page-1.html")
    all_products, page = [], 0

    while url and (max_pages is None or page < max_pages):
        page += 1
        log.info("Scraping page %d: %s", page, url)
        products, url = parse_page(fetch(url, session), url)
        all_products.extend(products)
        time.sleep(delay)  # be polite to the server

    log.info("Done: %d products from %d pages", len(all_products), page)
    return all_products


def save_to_excel(products, path):
    """Write the products to a formatted Excel file with a summary sheet."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"

    headers = list(products[0].keys()) if products else ["Title"]
    ws.append(headers)
    for item in products:
        ws.append([item[h] for h in headers])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    widths = {"Title": 60, "Price (GBP)": 14, "Rating (1-5)": 14, "In Stock": 10, "Link": 70}
    for i, h in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(h, 15)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Summary sheet
    summary = wb.create_sheet("Summary")
    prices = [p["Price (GBP)"] for p in products] or [0]
    rows = [
        ("Report generated", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Total products", len(products)),
        ("Average price (GBP)", round(sum(prices) / len(prices), 2)),
        ("Cheapest (GBP)", min(prices)),
        ("Most expensive (GBP)", max(prices)),
        ("5-star products", sum(1 for p in products if p["Rating (1-5)"] == 5)),
    ]
    for row in rows:
        summary.append(row)
    for cell in summary["A"]:
        cell.font = Font(bold=True)
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 20

    wb.save(path)
    log.info("Saved Excel report: %s", path)


def main():
    parser = argparse.ArgumentParser(description="Scrape books.toscrape.com into Excel")
    parser.add_argument("--pages", type=int, default=None, help="max pages to scrape (default: all)")
    parser.add_argument("--output", default="books.xlsx", help="Excel file name")
    args = parser.parse_args()

    products = scrape(max_pages=args.pages)
    save_to_excel(products, args.output)


if __name__ == "__main__":
    main()
