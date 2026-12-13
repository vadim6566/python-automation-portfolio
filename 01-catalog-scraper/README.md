# Product catalog scraper

Collects a full online product catalog into a clean spreadsheet you can sort and filter.

![products.xlsx opened in LibreOffice Calc](screenshots/products_sheet.png)

## What it does

1. Walks every listing page by following the "next" link (pagination).
2. Opens each product page in parallel and extracts title, category, price, rating, stock, UPC, image URL and description.
3. Cleans the data: prices become numbers, star ratings become 1–5, "In stock (12 available)" becomes `12`.
4. Exports:
   - `output/products.xlsx` with three sheets:
     - **Products**: all rows, frozen header, filters, price format, clickable links;
     - **Summary by category**: count, average/min/max price, average rating and units in stock;
     - **Run info**: source, time of collection, row count, failed pages, run time.
   - `output/products.csv`, UTF-8 with BOM, so Excel opens it correctly.

Reliability: automatic retries with back-off for 429/5xx responses, request timeouts and a polite delay between requests.
- A failed product page is logged and skipped. The files are still saved, but the script exits with an error code, so a partial catalog never looks like a clean run.
- A listing page that still fails after retries, or that shows no products (usually a changed layout), stops the run with a clear message.
- A rating or stock count the scraper doesn't recognise is left blank and counted in **Run info**, never written as 0.

## Demo result

Target: [books.toscrape.com](https://books.toscrape.com), a public sandbox made for scraping practice.

| Metric | Value |
|---|---|
| Products collected | 1,000 |
| Categories | 50 |
| Failed pages | 0 |
| Run time | about a minute (8 parallel workers) |

A full run in the terminal:

![Terminal output of a full run](screenshots/terminal_run.png)

The category summary sheet:

![Summary by category sheet](screenshots/summary_sheet.png)

## Run it

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows
pip install -r requirements.txt

python scraper.py                 # full catalog
python scraper.py --max-pages 3   # quick test
python scraper.py --workers 4 --delay 0.3 --out results
```

## Adapting it to another site

The pipeline stays the same; only the CSS selectors in `collect_product_urls()` and `parse_product()` change. Typical adaptations: login-protected catalogs, JavaScript-rendered pages (Playwright), scheduled runs, Google Sheets output, price-change tracking between runs.
