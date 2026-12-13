"""Catalog scraper: collects every product from a paginated online catalog
and exports a clean, analysis-ready Excel workbook and a CSV file.

Demo target: https://books.toscrape.com, a public sandbox built for scraping practice.
The same structure (listing pages -> product pages -> clean table) fits most shops,
directories and marketplaces; only the CSS selectors change.

Usage:
    python scraper.py                    # full catalog (50 pages, 1000 products)
    python scraper.py --max-pages 3      # quick test run
    python scraper.py --workers 4 --delay 0.3 --out results
"""
from __future__ import annotations

import argparse
import csv
import logging
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass, fields
from datetime import datetime
from pathlib import Path
from statistics import mean
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://books.toscrape.com/"
START_URL = urljoin(BASE_URL, "catalogue/page-1.html")
RATING_WORDS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

log = logging.getLogger("scraper")


@dataclass
class Product:
    title: str
    category: str
    price_gbp: float
    rating: int | None  # None = the page showed no rating we recognise (kept blank, never counted as 0)
    in_stock: int | None  # None = "In stock" without a number
    upc: str
    url: str
    image_url: str
    description: str


# ---------------------------------------------------------------- fetching

def make_session() -> requests.Session:
    """HTTP session with retries and back-off, so one flaky response never kills the run."""
    session = requests.Session()
    retry = Retry(
        total=4,
        backoff_factor=0.8,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
    )
    adapter = HTTPAdapter(max_retries=retry, pool_maxsize=16)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers["User-Agent"] = "Mozilla/5.0 (catalog-scraper demo)"
    return session


def fetch(session: requests.Session, url: str, delay: float) -> BeautifulSoup:
    resp = session.get(url, timeout=20)
    resp.raise_for_status()
    resp.encoding = "utf-8"
    if delay:
        time.sleep(delay)  # be polite to the server
    return BeautifulSoup(resp.text, "html.parser")


# ---------------------------------------------------------------- parsing

def collect_product_urls(session: requests.Session, max_pages: int | None, delay: float) -> list[str]:
    """Walk the listing pages via the 'next' link and collect product page URLs."""
    urls: list[str] = []
    page_url: str | None = START_URL
    page = 0
    while page_url and (max_pages is None or page < max_pages):
        soup = fetch(session, page_url, delay)
        page += 1
        links = soup.select("article.product_pod h3 a")
        if not links:  # an empty listing page usually means the site layout changed
            raise RuntimeError(f"No products on listing page {page_url}; check the CSS selectors")
        for link in links:
            urls.append(urljoin(page_url, link["href"]))
        nxt = soup.select_one("li.next a")
        page_url = urljoin(page_url, nxt["href"]) if nxt else None
        log.info("Listing page %d: %d products found so far", page, len(urls))
    return urls


def parse_product(session: requests.Session, url: str, delay: float) -> Product:
    soup = fetch(session, url, delay)
    main = soup.select_one("div.product_main")
    if main is None:
        raise ValueError("product block not found")

    title = main.h1.get_text(strip=True)
    price = float(re.sub(r"[^\d.]", "", main.select_one("p.price_color").get_text()))

    rating_classes = main.select_one("p.star-rating")["class"]
    rating = next((RATING_WORDS[c] for c in rating_classes if c in RATING_WORDS), None)

    stock_text = main.select_one("p.availability").get_text(" ", strip=True)
    match = re.search(r"(\d+)\s+available", stock_text)
    if match:
        in_stock = int(match.group(1))
    elif re.search(r"out of stock|unavailable", stock_text, re.I):
        in_stock = 0
    else:
        in_stock = None

    info = {
        th.get_text(strip=True): td.get_text(strip=True)
        for th, td in zip(soup.select("table.table th"), soup.select("table.table td"))
    }
    crumbs = soup.select("ul.breadcrumb li a")  # Home > Books > Category
    category = crumbs[-1].get_text(strip=True) if len(crumbs) >= 3 else ""

    desc = soup.select_one("#product_description + p")
    img = soup.select_one("#product_gallery img")

    return Product(
        title=title,
        category=category,
        price_gbp=price,
        rating=rating,
        in_stock=in_stock,
        upc=info.get("UPC", ""),
        url=url,
        image_url=urljoin(url, img["src"]) if img else "",
        description=desc.get_text(strip=True) if desc else "",
    )


def scrape(max_pages: int | None, workers: int, delay: float) -> tuple[list[Product], list[str]]:
    session = make_session()
    urls = collect_product_urls(session, max_pages, delay)
    products: list[Product] = []
    failed: list[str] = []
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(parse_product, session, url, delay): url for url in urls}
        for i, future in enumerate(as_completed(futures), 1):
            url = futures[future]
            try:
                products.append(future.result())
            except Exception as exc:  # keep going, report at the end
                failed.append(url)
                log.warning("Failed %s: %s", url, exc)
            if i % 100 == 0 or i == len(urls):
                log.info("Product pages: %d/%d", i, len(urls))
    products.sort(key=lambda p: (p.category, p.title))
    return products, failed


# ---------------------------------------------------------------- export

HEADER_FILL = PatternFill("solid", fgColor="1F2A44")
HEADER_FONT = Font(bold=True, color="FFFFFF")
COLUMNS = [  # (field, header, width, number format)
    ("title", "Title", 48, None),
    ("category", "Category", 18, None),
    ("price_gbp", "Price (GBP)", 12, '"£"#,##0.00'),
    ("rating", "Rating (1-5)", 12, "0"),
    ("in_stock", "In stock", 10, "0"),
    ("upc", "UPC", 18, None),
    ("url", "Product URL", 40, None),
    ("image_url", "Image URL", 40, None),
    ("description", "Description", 80, None),
]


def style_header(ws, headers: list[str], widths: list[int]) -> None:
    ws.append(headers)
    for col, width in enumerate(widths, 1):
        cell = ws.cell(row=1, column=col)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"


def write_excel(products: list[Product], path: Path, started: datetime, seconds: float, failed: int) -> None:
    wb = Workbook()

    # Sheet 1: all products
    ws = wb.active
    ws.title = "Products"
    style_header(ws, [c[1] for c in COLUMNS], [c[2] for c in COLUMNS])
    for p in products:
        ws.append([getattr(p, c[0]) for c in COLUMNS])
        for cell in ws[ws.max_row]:
            # Scraped text must stay text: a value starting with "=" would otherwise become a live formula.
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.data_type = "s"
    for col, (name, _, _, fmt) in enumerate(COLUMNS, 1):
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col)
            if fmt:
                cell.number_format = fmt
            if name in ("url", "image_url") and cell.value:
                cell.hyperlink = cell.value
                cell.font = Font(color="1F5FBF", underline="single")
    ws.auto_filter.ref = ws.dimensions

    # Sheet 2: summary by category
    summary = wb.create_sheet("Summary by category")
    style_header(
        summary,
        ["Category", "Products", "Avg price", "Min price", "Max price", "Avg rating", "Units in stock"],
        [22, 11, 12, 12, 12, 12, 15],
    )
    by_cat: dict[str, list[Product]] = {}
    for p in products:
        by_cat.setdefault(p.category, []).append(p)
    def avg_rating(items: list[Product]) -> float | None:
        known = [i.rating for i in items if i.rating is not None]  # blanks are skipped, not averaged as 0
        return round(mean(known), 2) if known else None

    def units(items: list[Product]) -> int:
        return sum(i.in_stock for i in items if i.in_stock is not None)

    rows = sorted(by_cat.items(), key=lambda kv: len(kv[1]), reverse=True)
    for cat, items in rows:
        prices = [i.price_gbp for i in items]
        summary.append([
            cat, len(items), round(mean(prices), 2), min(prices), max(prices), avg_rating(items), units(items),
        ])
    total_row = summary.max_row + 1
    summary.append([
        "TOTAL", len(products),
        round(mean(p.price_gbp for p in products), 2) if products else 0,
        min((p.price_gbp for p in products), default=0),
        max((p.price_gbp for p in products), default=0),
        avg_rating(products),
        units(products),
    ])
    for cell in summary[total_row]:
        cell.font = Font(bold=True)
    for row in summary.iter_rows(min_row=2, min_col=3, max_col=5):
        for cell in row:
            cell.number_format = '"£"#,##0.00'
    summary.auto_filter.ref = f"A1:G{total_row - 1}"

    # Sheet 3: run info, so the client knows when and how the data was collected
    meta = wb.create_sheet("Run info")
    for key, value in [
        ("Source", BASE_URL),
        ("Collected at", started.strftime("%Y-%m-%d %H:%M")),
        ("Products collected", len(products)),
        ("Pages that failed", failed),
        ("Unknown rating", sum(p.rating is None for p in products)),
        ("Unknown stock count", sum(p.in_stock is None for p in products)),
        ("Run time, seconds", round(seconds, 1)),
    ]:
        meta.append([key, value])
    meta.column_dimensions["A"].width = 22
    meta.column_dimensions["B"].width = 40
    for cell in meta["A"]:
        cell.font = Font(bold=True)

    wb.save(path)


def write_csv(products: list[Product], path: Path) -> None:
    # utf-8-sig so Excel opens special characters correctly
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=[f.name for f in fields(Product)])
        writer.writeheader()
        writer.writerows(asdict(p) for p in products)


# ---------------------------------------------------------------- main

def main() -> None:
    parser = argparse.ArgumentParser(description="Scrape a product catalog into Excel and CSV.")
    parser.add_argument("--max-pages", type=int, default=None, help="limit listing pages (default: all)")
    parser.add_argument("--workers", type=int, default=8, help="parallel requests (default: 8)")
    parser.add_argument("--delay", type=float, default=0.1, help="pause after each request, seconds")
    parser.add_argument("--out", type=Path, default=Path(__file__).parent / "output", help="output folder")
    args = parser.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(message)s", datefmt="%H:%M:%S")
    args.out.mkdir(parents=True, exist_ok=True)

    started = datetime.now()
    t0 = time.perf_counter()
    products, failed = scrape(args.max_pages, args.workers, args.delay)
    seconds = time.perf_counter() - t0

    xlsx_path = args.out / "products.xlsx"
    csv_path = args.out / "products.csv"
    write_excel(products, xlsx_path, started, seconds, len(failed))
    write_csv(products, csv_path)

    log.info("Done: %d products, %d failed, %.1f s", len(products), len(failed), seconds)
    log.info("Saved %s", xlsx_path)
    log.info("Saved %s", csv_path)
    if failed:  # the files are saved, but a partial catalog must not look like a clean run
        sys.exit(f"{len(failed)} product page(s) failed; see the log and the 'Run info' sheet.")


if __name__ == "__main__":
    main()
