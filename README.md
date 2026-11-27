# Book Catalogue Scraper

A Python web scraper that crawls an entire online catalogue, visits every product page, and delivers clean, analysis-ready data in **CSV, JSON and a formatted Excel workbook**.

Target site: [books.toscrape.com](https://books.toscrape.com), a sandbox site built for practising web scraping.

## Results

| Metric | Value |
|---|---|
| Products scraped | **1,000** (all 50 listing pages + 1,000 product pages) |
| Run time | **~78 seconds** (8 parallel workers) |
| Failed pages | 0 |
| Fields per product | 10 |

Sample output: [`output/books.xlsx`](output/books.xlsx), [`output/books.csv`](output/books.csv), [`output/books.json`](output/books.json)

| title | category | price_gbp | rating | in_stock |
|---|---|---|---|---|
| A Light in the Attic | Poetry | 51.77 | 3 | 22 |
| Tipping the Velvet | Historical Fiction | 53.74 | 1 | 20 |
| Soumission | Fiction | 50.10 | 1 | 20 |

## Features

- **Full crawl:** follows pagination automatically, for the whole site or a single category
- **Deep extraction:** title, category, price, star rating (as a number), stock count, reviews, UPC, description, image URL, product URL
- **Fast and polite:** parallel requests with a thread pool, delay between listing pages, connection pooling
- **Robust:** automatic retries with back-off on `429`/`5xx` errors, timeouts, and bad pages are logged and skipped instead of crashing the run
- **Clean data:** prices converted to numbers, ratings to integers 1–5, text encoding fixed (`£`, curly quotes), duplicates removed
- **Client-ready Excel:** styled header, frozen top row, filters, auto-sized columns, plus a *Summary by category* sheet (count, average price, average rating, total stock)

## Usage

```bash
pip install -r requirements.txt

python scraper.py                        # whole catalogue
python scraper.py --category travel      # one category
python scraper.py --list-categories      # show available categories
python scraper.py --pages 2 --workers 4  # quick test run
python scraper.py --out data/            # custom output folder
```

## Tech stack

Python 3 · requests · BeautifulSoup (lxml) · pandas · openpyxl · concurrent.futures

## Need data extracted?

I build custom scrapers for e-commerce sites, directories, real-estate listings, job boards and more, delivered as Excel, CSV, JSON or loaded straight into a database or Google Sheets.
