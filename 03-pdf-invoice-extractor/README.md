# PDF invoice extractor

Reads a folder of PDF invoices from different vendors and turns them into one clean, validated Excel workbook (plus CSV).
Built for accounts-payable and bookkeeping work where invoices arrive in many layouts and someone retypes them by hand.

![invoices.xlsx opened in LibreOffice Calc](screenshots/invoices_sheet.png)

## What it does

- **Header fields:** vendor, invoice number, invoice date, due date, client, currency, subtotal, tax, total.
- **Line items:** description, quantity, unit price, amount. Reads tables **with grid lines** and **plain text tables without lines**.
- **Different formats:**
  - US `$1,234.50`, UK `£1,234.50` and European `1 234,50 €` numbers, accounting negatives `(125.00)` and unit prices like `0.125`;
  - `09/16/2026`, `2026-10-23` and `12 October 2026` dates;
  - different labels for the same field (`Invoice No.`, `Invoice #`, `Inv. Ref`, `Total`, `Total due`, `Amount Due`, …).
- **Checks on every invoice:**
  - quantity x unit price = line amount;
  - line amounts add up to the subtotal (or, when no subtotal is printed, lines + tax = total);
  - subtotal + tax = total;
  - duplicate invoice numbers per vendor;
  - missing key fields.
- **Output:** `invoices.xlsx` with five sheets:
  - **Invoices:** one row per invoice, with an OK / CHECK status and the reason;
  - **Line items**;
  - **Checks:** every problem found, in plain words;
  - **Summary:** totals per vendor and currency, with checked-OK amounts kept apart from amounts that still need a look;
  - **Run info.**

  It also writes `invoices.csv`, `line_items.csv` and `invoices.json`.
- **One broken file does not stop the batch.** Files that fail to open are listed in the Checks sheet. If the input folder has no readable PDFs at all, the previous results are left untouched and the script exits with an error.

## Result on the demo set

24 invoices from 3 fictional vendors with 3 different layouts, currencies and date formats.

| Metric | Result |
|---|---|
| Invoices extracted | 24 / 24 |
| Header fields correct | 216 / 216 |
| Line items correct | 89 / 89 |
| Planted problems caught | 4 / 4, 0 false alarms |
| Run time | about 1 second |

The planted problems are:
- a re-used invoice number (flagged on both invoices);
- a line amount that is 0.50 off;
- a printed total that is 10.00 too high.

The Checks sheet lists them in plain words:

![Checks sheet](screenshots/checks_sheet.png)

One of the sample invoices (the line `1.5 x 45.00` is printed as 68.00 instead of 67.50):

![Sample invoice](screenshots/sample_invoice.png)

`check_accuracy.py` compares the output with `samples/ground_truth.json`, so these numbers can be reproduced.

**Note:** this is a demo set I generated. On a client's real invoices I first run a sample batch, measure accuracy the same way and adjust the rules for each layout before the full run. Scanned (image-only) PDFs need OCR first; that is a separate step.

## Run it

```bash
python -m venv .venv
.venv\Scripts\activate          # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt

python make_samples.py          # creates 24 demo invoices in samples/
python extract.py               # samples/ -> output/invoices.xlsx
python check_accuracy.py        # compares output with the ground truth
```

To use your own files, run `python extract.py --input path/to/pdfs --output results`.

## How it works

1. **Layout-aware text.** pdfplumber gives every word with its position. Words are grouped into visual lines, and a wide gap starts a new column. That way the left block (for example "Bill To") and the right block ("Invoice Date") on the same line don't run together.
2. **Header fields** are found by label patterns. Adding a new vendor's wording usually means adding one pattern.
3. **Line items** are read as a grid table when the PDF has ruling lines. Otherwise the extractor finds the header row (`Description / Qty / Price / Amount` or synonyms) and reads the aligned columns until the totals.
4. **Totals** are searched bottom-up. Percentages like `(8.25%)` and `@ 20%` are ignored, so the tax rate is never mistaken for the tax amount.
5. **Validation** uses exact decimal arithmetic (no floating-point rounding errors) with a 0.01 tolerance.

## Files

| File | Purpose |
|---|---|
| `extract.py` | the extractor and Excel/CSV writer |
| `make_samples.py` | generates the demo invoices and `ground_truth.json` |
| `check_accuracy.py` | accuracy report against the ground truth |
