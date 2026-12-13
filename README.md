# Python automation portfolio

Hi, I'm Vadims. These are demo projects that show the kind of work I take on: scraping websites into spreadsheets, pulling data out of PDFs, and small Telegram bots. Each folder has the code, the real output files and a README on how to run it.

| # | Project | What it does | Result |
|---|---|---|---|
| 1 | [Product catalog scraper](01-catalog-scraper/) | requests + BeautifulSoup, pagination, product pages, formatted Excel | 1,000 products from 50 categories in about a minute, 0 failed pages |
| 2 | [Telegram lead bot](02-telegram-lead-bot/) | python-telegram-bot, input checks, SQLite, Excel export | Lead form, instant alerts to the owner, status buttons, admin commands |
| 3 | [PDF invoice extractor](03-pdf-invoice-extractor/) | pdfplumber, tables with and without grid lines, math checks | 24 invoices in 3 layouts: 216/216 fields, 89/89 line items, 4/4 planted errors found |
| 4 | [JavaScript shop scraper](04-js-scraper/) | Playwright: AJAX pages and infinite scroll, every product page opened | 147 products from 26 AJAX pages, 0 failures; a plain HTML request sees 0 |

![Scraped catalog opened in LibreOffice Calc](01-catalog-scraper/screenshots/products_sheet.png)

When I do this for a client, I first send a small sample so we can agree on the fields and format, and only then run the whole thing. You get the files, the script and short instructions.

The data here is public test data (books.toscrape.com, the webscraper.io practice shop) or invoices I generated. No client data is stored in this repo.
