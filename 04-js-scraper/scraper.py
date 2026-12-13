"""Export Web Scraper's dynamic practice catalog with one Chromium tab."""
import argparse
import csv
import json
import logging
import re
import time
from datetime import datetime
from pathlib import Path
from statistics import mean

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import TimeoutError as BrowserTimeout, sync_playwright

OUT = Path(__file__).resolve().parent / "output"
ROOT = "https://webscraper.io/test-sites/e-commerce/"
HEADERS = ["Category", "Subcategory", "Title", "Price", "Description", "Reviews", "Stars", "URL"]
LINK = "a.title[href]"
DELAY = 0.55


def retry(action):
    for attempt in range(3):
        try:
            return action()
        except BrowserTimeout:
            if attempt == 2:
                raise
            logging.warning("Timed out. Retrying (%d/2)", attempt + 1)
            time.sleep(1)


def visit(page, url, selector=None):
    def load():
        time.sleep(DELAY)
        response = page.goto(url, wait_until="domcontentloaded", timeout=30000)
        if not response or not response.ok:
            raise RuntimeError(f"Navigation failed: {url} ({response})")
        if selector:
            page.locator(selector).first.wait_for(state="attached")
        else:
            page.wait_for_function(r"""prefix => [...document.links].some(a => {
                const url = a.href.split(/[?#]/)[0].replace(/\/$/, '');
                return url.startsWith(prefix) && !url.slice(prefix.length).includes('/')
                    && a.textContent.trim()
            })""", arg=url.rstrip("/") + "/")
    retry(load)


def children(page, parent):
    prefix = parent.rstrip("/") + "/"
    visit(page, parent)
    links = page.locator("a[href]").evaluate_all(
        "els => els.map(a => [a.href.split(/[?#]/)[0], a.textContent.trim()])"
    )
    result = {}
    for href, name in links:
        url = href.rstrip("/")
        if url.startswith(prefix) and "/" not in url[len(prefix):] and name:
            result[url] = " ".join(name.split())
    if not result:
        raise RuntimeError(f"No menu links under {parent}")
    return result


def discover(page, mode):
    for url, category in children(page, ROOT + mode).items():
        for link, subcategory in children(page, url).items():
            yield category, subcategory, link


def parse_card(html, url, category, subcategory):
    card = BeautifulSoup(html, "html.parser")
    link = card.select_one(LINK)
    title = (link.get("title") or link.get_text(strip=True)).strip()
    if not title or title.endswith(("...", "…")):
        raise ValueError("Missing full title")
    price = float(card.select_one(".price").get_text(strip=True).strip("$").replace(",", ""))
    description = card.select_one(".description").get_text(" ", strip=True)
    reviews = int(re.search(r"(\d+)\s+reviews?", card.get_text(" ", strip=True), re.I)[1])
    rating = card.select_one("[data-rating], .ratings")
    stars = len(rating.select(".ws-icon-star, .glyphicon-star, .fa-star, .bi-star-fill"))
    if not stars:
        stars = rating.get_text().count("★")
    if stars != int(rating.get("data-rating", stars or -1)) or not 0 <= stars <= 5 or not description:
        raise ValueError("Invalid rating or description")
    return [category, subcategory, title, price, description, reviews, stars, url]


def snapshot(page):
    return page.locator(LINK).evaluate_all("""links => links.map(a => [
        a.href, a.closest('.thumbnail, .card, .product-wrapper')?.outerHTML
    ])""")


def batches(page, mode, expected):
    cards = snapshot(page)
    yield cards
    if mode == "ajax":
        numbers = sorted({int(s.strip()) for s in page.locator("button").all_text_contents()
                          if s.strip().isdigit()})
        for number in numbers:
            if number <= 1:
                continue
            previous = [u for u, _ in cards]

            def advance():
                if [u for u, _ in snapshot(page)] == previous:
                    time.sleep(DELAY)
                    page.locator("button").filter(has_text=re.compile(rf"^\s*{number}\s*$")).first.click()
                page.wait_for_function("""([selector, old]) => {
                    const links = [...document.querySelectorAll(selector)];
                    return links.length && links.every(a => !old.includes(a.href))
                }""", arg=[LINK, previous])

            retry(advance)
            cards = snapshot(page)
            yield cards
        return

    while expected is None or len(cards) < expected:
        count = len(cards)

        def scroll():
            time.sleep(DELAY)
            page.locator(LINK).last.evaluate("a => a.scrollIntoView({block:'center'})")
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            page.wait_for_function("([s,n]) => document.querySelectorAll(s).length > n",
                                   arg=[LINK, count], timeout=5000)
        try:
            retry(scroll)
        except BrowserTimeout:
            return
        cards = snapshot(page)
        yield cards[count:]


def collect(page, mode, limit, info, menu):
    products = {}
    logging.info("Found %d subcategories", len(menu))
    for category, subcategory, url in menu:
        seen = set()
        try:
            visit(page, url, LINK)
            match = re.search(r"\b([\d,]+)\s+items?\b", page.locator("body").inner_text(), re.I)
            expected = int(match[1].replace(",", "")) if match else None
            for cards in batches(page, mode, expected):
                info["Pages visited"] += 1
                logging.info("%s / %s | batch %d | %d cards", category, subcategory,
                             info["Pages visited"], len(cards))
                for href, html in cards:
                    if href in seen:
                        continue
                    seen.add(href)
                    if href in products:
                        continue
                    try:
                        products[href] = parse_card(html, href, category, subcategory)
                    except Exception as exc:
                        logging.error("Product %s: %s", href, exc)
                        info["Failures"] += 1
                    if limit and len(products) >= limit:
                        return list(products.values())
            if expected is not None and len(seen) != expected:
                raise ValueError(f"Found {len(seen)} unique links, expected {expected}")
        except Exception as exc:
            logging.error("Listing %s: %s", url, exc)
            info["Failures"] += 1
    return list(products.values())


DETAIL_JS = """() => {
    const box = document.querySelector('.ratings');
    const count = box?.querySelector('[itemprop=reviewCount]')?.textContent.trim();
    const desc = document.querySelector('.description');
    return [count ?? null, box ? box.querySelectorAll('.ws-icon-star').length : null,
            desc ? desc.textContent.trim() : ''];
}"""


def enrich(page, rows, info):
    """Reads reviews, stars and description from each product page.

    On this test site the AJAX listing cards show placeholder ratings (always 5 stars) that differ from
    the product page, so the product page is treated as the source of truth.
    """
    for n, row in enumerate(rows, 1):
        row[5] = row[6] = None  # listing values are placeholders: leave blank unless the product page confirms them
        try:
            visit(page, row[7], ".ratings [itemprop=reviewCount]")
            count, stars, description = page.evaluate(DETAIL_JS)
            if count is None or stars is None or not 0 <= stars <= 5:
                raise ValueError("Rating block not found")
            row[5], row[6] = int(count), stars
            if description:
                row[4] = " ".join(description.split())
            info["Detail pages"] += 1
        except Exception as exc:
            logging.error("Detail %s: %s", row[7], exc)
            info["Failures"] += 1
        if n % 25 == 0 or n == len(rows):
            logging.info("Detail pages: %d/%d", n, len(rows))


def export(rows, info):
    OUT.mkdir(exist_ok=True)
    book = Workbook()
    products = book.active
    products.title = "Products"
    products.append(HEADERS)
    groups = {}
    for row in rows:
        products.append(row)
        for text_cell in products[products.max_row]:
            # Scraped text must stay text: a value starting with "=" would otherwise become a live formula.
            if isinstance(text_cell.value, str) and text_cell.value.startswith("="):
                text_cell.data_type = "s"
        cell = products.cell(products.max_row, 8)
        cell.hyperlink = cell.value
        cell.style = "Hyperlink"
        groups.setdefault(tuple(row[:2]), []).append(row[3])
    summary = book.create_sheet("Summary")
    summary.append(["Category", "Subcategory", "Products", "Min price", "Avg price", "Max price"])
    for key, prices in groups.items():
        summary.append([*key, len(prices), min(prices), round(mean(prices), 2), max(prices)])
    run = book.create_sheet("Run info")
    run.append(["Metric", "Value"])
    for key, value in info.items():
        run.append([key, value])
    for sheet, widths, money in [
        (products, [18, 18, 40, 15, 75, 12, 10, 70], [4]),
        (summary, [18, 18, 14, 16, 16, 16], [4, 5, 6]),
        (run, [24, 38], []),
    ]:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        sheet.row_dimensions[1].height = 23
        for i, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(i)].width = width
            header = sheet.cell(1, i)
            header.fill = PatternFill("solid", fgColor="1F2A44")
            header.font = Font(color="FFFFFF", bold=True)
            if i in money:
                for cell in sheet[get_column_letter(i)][1:]:
                    cell.number_format = '"$"#,##0.00'
    book.save(OUT / "products.xlsx")
    with (OUT / "products.csv").open("w", newline="", encoding="utf-8-sig") as file:
        csv.writer(file).writerows([HEADERS, *rows])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--mode", choices=["ajax", "scroll"], default="ajax")
    parser.add_argument("--limit", type=int, help="Maximum unique products")
    parser.add_argument("--headed", action="store_true")
    args = parser.parse_args()
    if args.limit is not None and args.limit < 1:
        parser.error("--limit must be positive")
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    start = time.monotonic()
    info = {"Mode": args.mode, "Start time": datetime.now().astimezone().isoformat(timespec="seconds"),
            "Limit": args.limit or "All", "Pages visited": 0, "Detail pages": 0, "Failures": 0}
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=not args.headed)
        page = browser.new_page()
        page.set_default_timeout(12000)
        menu = list(discover(page, args.mode))
        rows = collect(page, args.mode, args.limit, info, menu)
        enrich(page, rows, info)
        browser.close()
    if not rows:
        raise SystemExit("No usable products. Existing exports left untouched.")
    info.update({"Products": len(rows), "Duration (s)": round(time.monotonic() - start, 1)})
    export(rows, info)
    (OUT / "listings.json").write_text(json.dumps(menu, indent=2), encoding="utf-8")
    logging.info("%s", info)
    if info["Failures"] or (args.limit and len(rows) < args.limit):
        raise SystemExit("Partial results saved. Check the log.")


if __name__ == "__main__":
    main()
