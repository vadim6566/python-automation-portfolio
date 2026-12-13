# Python Automation Portfolio

Small, tested Python tools that turn manual data work into one command. Every project here runs end to end and includes its real output files.

| # | Project | What it shows | Result |
|---|---|---|---|
| 1 | [Product catalog scraper](01-catalog-scraper/) | requests + BeautifulSoup, pagination, detail pages, formatted Excel | 1,000 products from 50 categories in about one minute, 0 failed pages |
| 2 | [Telegram lead bot](02-telegram-lead-bot/) | python-telegram-bot, input validation, SQLite mini CRM, Excel export | Lead form, instant owner alerts, status buttons, admin commands |
| 3 | [PDF invoice extractor](03-pdf-invoice-extractor/) | pdfplumber, layout-aware parsing, validation checks | 24 invoices in 3 layouts: 216/216 fields, 89/89 line items, 4/4 planted errors caught |
| 4 | [JavaScript shop scraper](04-js-scraper/) | Playwright: AJAX pagination and infinite scroll, every product page opened | 147 products from 26 AJAX pages, 0 failures; a plain HTML parser sees 0 |

## How I work
- I confirm the exact output (fields, format, sample rows) before the full run.
- Every delivery includes a short report: row counts, empty values, anything that needs a human look.
- Code comes with a README and simple run instructions.

All demo data is public test data or generated samples; no real client data is stored here.
