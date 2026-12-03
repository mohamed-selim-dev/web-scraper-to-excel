# Web Scraper → Excel Report

A Python tool that collects product data from a website and turns it into a clean, ready-to-use Excel report, in one command.

Built on [books.toscrape.com](https://books.toscrape.com), a public sandbox site made for scraping practice. The same approach works for e-commerce stores, real-estate listings, directories and price monitoring.

## What it does
- Visits every listing page automatically (follows the "next" button)
- Extracts **title, price, rating, stock status and product link**
- Retries failed requests and waits between pages (polite to the server)
- Exports a **formatted Excel file**:
  - `Products` sheet with styled headers, filters and frozen header row
  - `Summary` sheet: total products, average / min / max price, top-rated count

## Example output
| Title | Price (GBP) | Rating (1-5) | In Stock | Link |
|---|---|---|---|---|
| A Light in the Attic | 51.77 | 3 | Yes | https://books.toscrape.com/catalogue/... |
| Tipping the Velvet | 53.74 | 1 | Yes | https://books.toscrape.com/catalogue/... |
| Soumission | 50.10 | 1 | Yes | https://books.toscrape.com/catalogue/... |

**Summary (3 pages):** 60 products · average price £35.00 · cheapest £12.84 · most expensive £57.31 · 14 five-star products

Run it and you get `books.xlsx` with both sheets ready to filter, sort or share.

## How to run
```bash
pip install -r requirements.txt
python scraper.py                  # all pages (~1,000 products)
python scraper.py --pages 3        # first 3 pages only
python scraper.py --output report.xlsx
```
On Windows you can also double-click `run_demo.bat`.

## Tech
Python · requests · BeautifulSoup · openpyxl

## Need something similar?
I build custom scrapers and automation scripts that save hours of manual copy-paste work: price tracking, lead lists, product catalogs, listings and more.
