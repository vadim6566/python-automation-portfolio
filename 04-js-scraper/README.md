# JavaScript-rendered shop → Excel

Collects a product catalog from a shop that loads products as you click page buttons or scroll.

## What it does

1. Finds categories and subcategories in the shop menu.
2. Walks numbered pages in AJAX mode or loads more products by scrolling.
3. Reads the full title, price and product link from each listing card. Then it opens every product page for the review count, stars and description. On this shop the AJAX listing shows placeholder ratings (always 5 stars), so the product page is the source of truth: if a product page fails, its reviews and stars stay blank instead of keeping the placeholders. Keeps one row per URL.
4. Writes `output/products.csv` in UTF-8 with BOM and `output/products.xlsx` with three sheets.
   - **Products** has filters, a frozen header, clickable URLs and numeric prices.
   - **Summary** shows product counts and minimum, average and maximum prices by subcategory.
   - **Run info** records the mode, start time, duration, listing batches visited, products and failures.

## Demo result

<!-- results -->
![Cover](portfolio/cover.png)

Full AJAX run on Web Scraper’s public practice shop.

| Metric | Value |
|---|---:|
| Products in initial HTML | 0 |
| Products with Playwright | 147 |
| Subcategories | 3 |
| AJAX listing pages | 26 |
| Product pages opened | 147 |
| Failures | 0 |
| Run time | 145.4 s |

[Comparison by subcategory](output/static_vs_js.txt)
<!-- /results -->

## Run it

Use Python 3.10+ and Microsoft Edge for the optional portfolio cover. From this directory on Windows, run

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m playwright install chromium

python scraper.py --mode scroll --limit 24
python scraper.py
python compare_static.py
python portfolio/make_cover.py
```

Add `--headed` to watch the browser. The limit applies to unique products across the whole run. Each scrape replaces the exports, so run the full AJAX demo last. The cover script also refreshes the measured results in this README.

## How it works

The [AJAX shop](https://webscraper.io/test-sites/e-commerce/ajax) keeps the same address when the page changes. Playwright clicks a page number and waits for the previous product links to be replaced. On the [scroll shop](https://webscraper.io/test-sites/e-commerce/scroll), it waits for the link count to grow until the advertised total is reached or repeated scrolls yield no new cards.

One Chromium tab works through the listings sequentially with a 0.55-second delay between actions. The scraper retries timeouts twice, logs malformed products and continues. It checks unique links against the advertised total when available. Failed listings and products count as failures. A partial export gives a nonzero exit code.

The scraper uses the title attribute to recover shortened names. It counts star icons on each product page. It saves the discovered listing addresses in `output/listings.json`. The comparison script requests each address once with requests and counts product links in the initial HTML with BeautifulSoup. It compares those counts with the full CSV in `output/static_vs_js.txt`. This measures what a simple HTML parser sees. A custom client for the shop’s data endpoints could produce different results.

## Scope

Web Scraper provides these public test sites for practice. A real shop may need different selectors, login support and additional work for anti-bot protection. Check permissions, site terms and robots.txt rules before collecting data.
