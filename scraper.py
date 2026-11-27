"""Book catalogue scraper.

Scrapes https://books.toscrape.com (a sandbox site built for scraping practice):
follows pagination, opens every product page, and exports clean data to
CSV, JSON and a formatted Excel workbook with a per-category summary.

Usage:
    python scraper.py                       # whole catalogue (1,000 books)
    python scraper.py --category travel     # one category
    python scraper.py --pages 3 --workers 4 # first 3 listing pages
"""
from __future__ import annotations

import argparse
import logging
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://books.toscrape.com/"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

log = logging.getLogger("scraper")


@dataclass
class Book:
    title: str
    category: str
    price_gbp: float
    rating: int
    in_stock: int
    reviews: int
    upc: str
    description: str
    image_url: str
    product_url: str


# --------------------------------------------------------------------------- #
# HTTP
# --------------------------------------------------------------------------- #
def make_session(retries: int = 3) -> requests.Session:
    """Session with connection pooling, retries and back-off on 429/5xx."""
    session = requests.Session()
    session.headers["User-Agent"] = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) portfolio-book-scraper/1.0"
    )
    retry = Retry(
        total=retries,
        backoff_factor=0.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
    )
    adapter = HTTPAdapter(max_retries=retry, pool_maxsize=16)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


def get_soup(session: requests.Session, url: str) -> BeautifulSoup:
    response = session.get(url, timeout=20)
    response.raise_for_status()
    response.encoding = "utf-8"  # site omits charset; avoids "Â£" artefacts
    return BeautifulSoup(response.text, "lxml")


# --------------------------------------------------------------------------- #
# Crawling and parsing
# --------------------------------------------------------------------------- #
def list_categories(session: requests.Session) -> dict[str, str]:
    soup = get_soup(session, BASE_URL)
    return {
        a.get_text(strip=True).lower(): urljoin(BASE_URL, a["href"])
        for a in soup.select("div.side_categories ul li ul li a")
    }


def collect_product_urls(
    session: requests.Session, start_url: str, max_pages: int | None, delay: float
) -> list[str]:
    """Walk listing pages via the 'next' link and collect product URLs."""
    urls: list[str] = []
    url: str | None = start_url
    page = 0
    while url and (max_pages is None or page < max_pages):
        soup = get_soup(session, url)
        page += 1
        links = [urljoin(url, a["href"]) for a in soup.select("article.product_pod h3 a")]
        urls.extend(links)
        log.info("Listing page %d: %d products (running total %d)", page, len(links), len(urls))
        next_link = soup.select_one("li.next a")
        url = urljoin(url, next_link["href"]) if next_link else None
        if url and delay:
            time.sleep(delay)
    return urls


def _to_float(text: str) -> float:
    cleaned = re.sub(r"[^\d.]", "", text)
    return float(cleaned) if cleaned else 0.0


def parse_book(session: requests.Session, url: str) -> Book:
    soup = get_soup(session, url)
    info = {
        row.th.get_text(strip=True): row.td.get_text(strip=True)
        for row in soup.select("table.table-striped tr")
    }

    stock = re.search(r"\((\d+) available\)", info.get("Availability", ""))
    rating_tag = soup.select_one("div.product_main p.star-rating")
    rating = 0
    if rating_tag:
        rating = next((RATINGS[c] for c in rating_tag.get("class", []) if c in RATINGS), 0)

    description = soup.select_one("#product_description ~ p")
    crumbs = soup.select("ul.breadcrumb li a")
    image = soup.select_one("#product_gallery img")

    return Book(
        title=soup.select_one("div.product_main h1").get_text(strip=True),
        category=crumbs[2].get_text(strip=True) if len(crumbs) > 2 else "",
        price_gbp=_to_float(info.get("Price (incl. tax)", "")),
        rating=rating,
        in_stock=int(stock.group(1)) if stock else 0,
        reviews=int(info.get("Number of reviews", "0") or 0),
        upc=info.get("UPC", ""),
        description=description.get_text(strip=True) if description else "",
        image_url=urljoin(url, image["src"]) if image else "",
        product_url=url,
    )


def scrape_details(session: requests.Session, urls: list[str], workers: int) -> list[Book]:
    """Fetch product pages in parallel; failures are logged, not fatal."""
    books: list[Book] = []
    failed: list[str] = []
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(parse_book, session, u): u for u in urls}
        for done, future in enumerate(as_completed(futures), start=1):
            url = futures[future]
            try:
                books.append(future.result())
            except Exception as exc:  # noqa: BLE001 - keep scraping on bad pages
                failed.append(url)
                log.warning("Failed %s: %s", url, exc)
            if done % 100 == 0 or done == len(urls):
                log.info("Product pages: %d/%d", done, len(urls))
    if failed:
        log.warning("%d pages failed and were skipped", len(failed))
    return books


# --------------------------------------------------------------------------- #
# Export
# --------------------------------------------------------------------------- #
def _style_sheet(ws) -> None:
    header_fill = PatternFill("solid", fgColor="305496")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column in ws.columns:
        longest = max((len(str(c.value)) for c in column[:300] if c.value is not None), default=0)
        ws.column_dimensions[column[0].column_letter].width = min(max(longest + 2, 10), 60)


def export(books: list[Book], out_dir: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    out_dir.mkdir(parents=True, exist_ok=True)
    df = (
        pd.DataFrame([asdict(b) for b in books])
        .drop_duplicates(subset="upc")
        .sort_values(["category", "title"])
        .reset_index(drop=True)
    )
    summary = (
        df.groupby("category")
        .agg(
            books=("title", "count"),
            avg_price_gbp=("price_gbp", "mean"),
            avg_rating=("rating", "mean"),
            total_stock=("in_stock", "sum"),
        )
        .round(2)
        .sort_values("books", ascending=False)
        .reset_index()
    )

    df.to_csv(out_dir / "books.csv", index=False, encoding="utf-8-sig")  # BOM: opens cleanly in Excel
    df.to_json(out_dir / "books.json", orient="records", indent=2, force_ascii=False)
    with pd.ExcelWriter(out_dir / "books.xlsx", engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Books", index=False)
        summary.to_excel(writer, sheet_name="Summary by category", index=False)
        for ws in writer.book.worksheets:
            _style_sheet(ws)
    return df, summary


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Scrape books.toscrape.com into CSV/JSON/Excel.")
    p.add_argument("--category", help="Scrape one category only, e.g. 'travel' or 'mystery'.")
    p.add_argument("--pages", type=int, help="Max listing pages to crawl (default: all).")
    p.add_argument("--workers", type=int, default=8, help="Parallel requests for product pages.")
    p.add_argument("--delay", type=float, default=0.2, help="Seconds to wait between listing pages.")
    p.add_argument("--out", type=Path, default=Path("output"), help="Output folder.")
    p.add_argument("--list-categories", action="store_true", help="Print categories and exit.")
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)-7s %(message)s", datefmt="%H:%M:%S")
    session = make_session()

    start_url = BASE_URL
    if args.category or args.list_categories:
        categories = list_categories(session)
        if args.list_categories:
            print("\n".join(sorted(categories)))
            return 0
        start_url = categories.get(args.category.lower())
        if not start_url:
            log.error("Unknown category %r. Use --list-categories to see options.", args.category)
            return 2

    started = time.perf_counter()
    urls = collect_product_urls(session, start_url, args.pages, args.delay)
    books = scrape_details(session, urls, args.workers)
    if not books:
        log.error("No books scraped.")
        return 1
    df, summary = export(books, args.out)
    elapsed = time.perf_counter() - started

    print(f"\nScraped {len(df)} books in {elapsed:.1f}s -> {args.out.resolve()}")
    print("Files: books.csv, books.json, books.xlsx")
    print("\nTop categories:")
    print(summary.head(5).to_string(index=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
