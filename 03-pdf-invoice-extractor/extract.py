"""Extracts invoice data from a folder of PDFs into a checked, formatted Excel workbook.

Works on text-based PDFs with different layouts: it reads labelled header fields
(invoice number, dates, client, totals), line-item tables with or without grid lines,
and numbers in US ($1,234.50), UK (£1,234.50) and European (1 234,50 €) formats.
Every invoice is then validated: qty x price, lines vs subtotal, subtotal + tax vs total,
duplicate invoice numbers and missing fields.

    python extract.py                          # samples/ -> output/
    python extract.py --input invoices --output results
"""
from __future__ import annotations

import argparse
import csv
import json
import logging
import re
import sys
import time
from collections import defaultdict
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

log = logging.getLogger("invoices")
CENT = Decimal("0.01")
TOLERANCE = Decimal("0.01")
SEGMENT_GAP = 10  # points between words that start a new column on the same line

# ---------- label patterns (case-insensitive, matched against one text segment) ----------
FIELD_PATTERNS = {
    "invoice_no": [r"^(?:invoice\s*(?:no\.?|number|#)|inv\.?\s*(?:ref|no)\.?)\s*:?\s*(?P<v>[A-Z0-9][\w/\-.]*)$"],
    "invoice_date": [r"^(?:invoice\s+|issue\s+)?date\s*:?\s*(?P<v>.+)$"],
    "due_date": [r"^(?:due\s+date|payment\s+due|date\s+due)\s*:?\s*(?P<v>.+)$"],
    "client": [r"^(?:bill\s+to|billed\s+to|customer|invoice\s+to|sold\s+to|client)\s*:?\s*(?P<v>.+)$"],
}
TOTAL_LABELS = {
    "subtotal": r"^(?:sub\s*-?\s*total|net\s+total|net\s+amount|net)\b",
    "tax": r"^(?:sales\s+tax|vat|tax|gst)\b",
    "total": r"^(?:total\s+due|grand\s+total|amount\s+due|balance\s+due|total)\b",
}
COLUMN_NAMES = {
    "description": ("description", "item", "service", "product", "details"),
    "qty": ("qty", "quantity", "units", "hours", "hrs"),
    "unit_price": ("unit price", "price", "rate", "unit cost"),
    "amount": ("amount", "net", "line total", "total"),
}
MONTHS = {m.lower(): i for i, m in enumerate(
    ["January", "February", "March", "April", "May", "June", "July", "August",
     "September", "October", "November", "December"], start=1)}
AMOUNT_RE = re.compile(r"[-–]?\s*[$€£]?\s*\d[\d\s.,]*\d(?:\s*[€$£]|\s*(?:EUR|USD|GBP))?|[$€£]?\s*\d")
PERCENT_RE = re.compile(r"\(?\s*\d+(?:[.,]\d+)?\s*%\s*\)?|@")


@dataclass
class LineItem:
    description: str
    qty: Decimal | None
    unit_price: Decimal | None
    amount: Decimal | None


@dataclass
class Invoice:
    file: str
    vendor: str = ""
    invoice_no: str = ""
    invoice_date: date | None = None
    due_date: date | None = None
    client: str = ""
    currency: str = ""
    subtotal: Decimal | None = None
    tax: Decimal | None = None
    total: Decimal | None = None
    lines: list[LineItem] = field(default_factory=list)
    table_mode: str = ""
    issues: list[tuple[str, str]] = field(default_factory=list)

    @property
    def status(self) -> str:
        return "CHECK" if self.issues else "OK"


# ---------- parsing helpers ----------

def parse_amount(text: str | None) -> Decimal | None:
    """'$1,234.50', '1 234,50 €', '£55.00', '68,00', '(125.00)' -> Decimal."""
    if not text:
        return None
    negative = bool(re.fullmatch(r"\s*\(.*\d.*\)\s*", text))  # accounting style: (125.00) means -125.00
    s = re.sub(r"[^\d,.\-]", "", text.replace("–", "-"))
    if not re.search(r"\d", s):
        return None
    if "," in s and "." in s:
        dec = "," if s.rfind(",") > s.rfind(".") else "."
    elif "," in s:
        dec = "," if re.search(r",\d{1,2}$", s) or re.fullmatch(r"-?0,\d+", s) else None
    elif "." in s:
        # '0.125' is a unit price, not 125: a thousands group never follows a lone zero
        dec = "." if re.search(r"\.\d{1,2}$", s) or re.fullmatch(r"-?0\.\d+", s) else None
    else:
        dec = None
    if dec == ",":
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
        if dec is None:
            s = s.replace(".", "")
    try:
        value = Decimal(s)
    except InvalidOperation:
        return None
    return -abs(value) if negative else value


def parse_qty(text: str) -> Decimal | None:
    t = text.strip()
    if not re.fullmatch(r"\d+(?:[.,]\d+)?", t):
        return None
    return Decimal(t.replace(",", "."))


def parse_date(text: str | None, prefer_us: bool) -> date | None:
    if not text:
        return None
    t = text.strip().rstrip(".")
    if m := re.search(r"(\d{4})-(\d{2})-(\d{2})", t):
        return date(int(m[1]), int(m[2]), int(m[3]))
    if m := re.search(r"(\d{1,2})[/.](\d{1,2})[/.](\d{4})", t):
        a, b, y = int(m[1]), int(m[2]), int(m[3])
        if a > 12 or (not prefer_us and b <= 12):
            a, b = b, a  # day first -> swap to (month, day)
        return date(y, a, b)
    if m := re.search(r"(\d{1,2})\s+([A-Za-z]+)\.?,?\s+(\d{4})", t):
        mon = next((n for name, n in MONTHS.items() if name.startswith(m[2].lower()[:3])), None)
        if mon:
            return date(int(m[3]), mon, int(m[1]))
    if m := re.search(r"([A-Za-z]+)\.?\s+(\d{1,2}),?\s+(\d{4})", t):
        mon = next((n for name, n in MONTHS.items() if name.startswith(m[1].lower()[:3])), None)
        if mon:
            return date(int(m[3]), mon, int(m[2]))
    return None


def detect_currency(text: str) -> str:
    counts = {"USD": text.count("$") + text.count("USD"), "EUR": text.count("€") + text.count("EUR"),
              "GBP": text.count("£") + text.count("GBP")}
    best = max(counts, key=counts.get)
    return best if counts[best] else ""


def money(v: Decimal) -> Decimal:
    return v.quantize(CENT, ROUND_HALF_UP)


# ---------- layout: words -> lines -> column segments ----------

def page_lines(page) -> list[list[str]]:
    """Groups words into visual lines, then splits each line into segments at wide gaps."""
    words = sorted(page.extract_words(x_tolerance=2, y_tolerance=3), key=lambda w: (round(w["top"]), w["x0"]))
    rows: list[list[dict]] = []
    for w in words:
        if rows and abs(rows[-1][0]["top"] - w["top"]) < 3:
            rows[-1].append(w)
        else:
            rows.append([w])
    lines = []
    for row in rows:
        row.sort(key=lambda w: w["x0"])
        segments, current, prev = [], [], None
        for w in row:
            if prev is not None and w["x0"] - prev["x1"] > SEGMENT_GAP:
                segments.append(" ".join(current))
                current = []
            current.append(w["text"])
            prev = w
        segments.append(" ".join(current))
        lines.append(segments)
    return lines


def find_field(lines: list[list[str]], patterns: list[str]) -> str:
    for segments in lines:
        for seg in segments:
            for p in patterns:
                if m := re.match(p, seg, re.IGNORECASE):
                    return m["v"].strip()
    return ""


def find_vendor(page) -> str:
    """The vendor name is usually the biggest text at the top that isn't the word INVOICE."""
    words = [w for w in page.extract_words(extra_attrs=["size"])
             if w["top"] < page.height * 0.2 and not re.fullmatch(r"(?i)invoice|tax\s*invoice", w["text"])]
    if not words:
        return ""
    biggest = max(w["size"] for w in words)
    top = min(w["top"] for w in words if abs(w["size"] - biggest) < 0.5)
    name = [w for w in words if abs(w["size"] - biggest) < 0.5 and abs(w["top"] - top) < 3]
    return " ".join(w["text"] for w in sorted(name, key=lambda w: w["x0"]))


def find_totals(lines: list[list[str]]) -> dict[str, Decimal | None]:
    found: dict[str, Decimal | None] = {k: None for k in TOTAL_LABELS}
    for segments in reversed(lines):  # totals live at the bottom: search upwards
        for i, seg in enumerate(segments):
            for key, pattern in TOTAL_LABELS.items():
                if found[key] is not None or not re.match(pattern, seg, re.IGNORECASE):
                    continue
                if key == "total" and re.match(TOTAL_LABELS["subtotal"], seg, re.IGNORECASE):
                    continue
                rest = PERCENT_RE.sub(" ", re.sub(pattern, "", seg, count=1, flags=re.IGNORECASE))
                candidates = [rest] + segments[i + 1:]
                for cand in candidates:
                    cand = PERCENT_RE.sub(" ", cand)
                    if m := AMOUNT_RE.search(cand):
                        found[key] = parse_amount(m.group())
                        break
                break
    return found


def _column_map(header: list[str]) -> dict[str, int] | None:
    cols: dict[str, int] = {}
    for idx, cell in enumerate(header):
        name = re.sub(r"\s+", " ", (cell or "").strip().lower())
        for key, names in COLUMN_NAMES.items():
            if key not in cols and name in names:
                cols[key] = idx
                break
    return cols if {"description", "amount"} <= cols.keys() else None


def _make_item(cells: list[str], cols: dict[str, int]) -> LineItem | None:
    get = lambda k: (cells[cols[k]] or "").strip() if k in cols and cols[k] < len(cells) else ""
    desc, amount = get("description"), parse_amount(get("amount"))
    if not desc or amount is None:
        return None
    return LineItem(desc, parse_qty(get("qty")) if get("qty") else None, parse_amount(get("unit_price")), amount)


def lines_from_grid(page) -> list[LineItem]:
    """Tables drawn with grid lines."""
    for table in page.extract_tables():
        for h, header in enumerate(table):
            cols = _column_map(header)
            if cols:
                items = [_make_item(row, cols) for row in table[h + 1:]]
                return [i for i in items if i]
    return []


def lines_from_text(lines: list[list[str]]) -> list[LineItem]:
    """Tables without grid lines: find the header row, then read rows until the totals."""
    for h, segments in enumerate(lines):
        cols = _column_map(segments)
        if not cols:
            continue
        items = []
        for row in lines[h + 1:]:
            if any(re.match(p, row[0], re.IGNORECASE) for p in TOTAL_LABELS.values()):
                break
            if len(row) != len(segments):
                continue
            if item := _make_item(row, cols):
                items.append(item)
        return items
    return []


def extract_invoice(path: Path) -> Invoice:
    inv = Invoice(file=path.name)
    with pdfplumber.open(path) as pdf:
        page = pdf.pages[0]
        all_text = "\n".join(p.extract_text() or "" for p in pdf.pages)
        lines = [seg for p in pdf.pages for seg in page_lines(p)]
        inv.vendor = find_vendor(page)
        inv.currency = detect_currency(all_text)
        prefer_us = inv.currency == "USD"
        inv.invoice_no = find_field(lines, FIELD_PATTERNS["invoice_no"])
        inv.invoice_date = parse_date(find_field(lines, FIELD_PATTERNS["invoice_date"]), prefer_us)
        inv.due_date = parse_date(find_field(lines, FIELD_PATTERNS["due_date"]), prefer_us)
        inv.client = find_field(lines, FIELD_PATTERNS["client"])
        totals = find_totals(lines)
        inv.subtotal, inv.tax, inv.total = totals["subtotal"], totals["tax"], totals["total"]
        inv.lines = [item for p in pdf.pages for item in lines_from_grid(p)]
        inv.table_mode = "grid"
        if not inv.lines:
            inv.lines, inv.table_mode = lines_from_text(lines), "text"
    return inv


# ---------- validation ----------

def validate(invoices: list[Invoice]) -> None:
    for inv in invoices:
        for name in ("invoice_no", "invoice_date", "total"):
            if getattr(inv, name) in (None, ""):  # a zero total is a value, not a missing field
                inv.issues.append(("MISSING_FIELD", f"{name} not found"))
        if not inv.lines:
            inv.issues.append(("MISSING_FIELD", "no line items found"))
        for n, item in enumerate(inv.lines, start=1):
            if item.qty is not None and item.unit_price is not None and item.amount is not None:
                expected = money(item.qty * item.unit_price)
                if abs(expected - item.amount) > TOLERANCE:
                    inv.issues.append(("LINE_MATH", f"line {n}: {item.qty} x {item.unit_price} = {expected}, "
                                                    f"invoice shows {item.amount}"))
        lines_sum = sum((i.amount for i in inv.lines if i.amount is not None), Decimal(0))
        if inv.lines and inv.subtotal is not None:
            if abs(lines_sum - inv.subtotal) > TOLERANCE:
                inv.issues.append(("LINES_VS_SUBTOTAL", f"lines add up to {lines_sum}, subtotal is {inv.subtotal}"))
        elif inv.lines and inv.total is not None:
            # No subtotal printed: check the lines (plus tax, if any) against the total instead.
            expected = lines_sum + (inv.tax or Decimal(0))
            if abs(expected - inv.total) > TOLERANCE:
                inv.issues.append(("LINES_VS_TOTAL", f"lines + tax = {expected}, invoice shows {inv.total}"))
        if None not in (inv.subtotal, inv.tax, inv.total) and abs(inv.subtotal + inv.tax - inv.total) > TOLERANCE:
            inv.issues.append(("TOTAL_MISMATCH", f"subtotal + tax = {inv.subtotal + inv.tax}, "
                                                 f"invoice shows {inv.total}"))
    seen: dict[tuple[str, str], list[Invoice]] = defaultdict(list)
    for inv in invoices:
        if inv.invoice_no:
            seen[(inv.vendor, inv.invoice_no)].append(inv)
    for (vendor, number), group in seen.items():
        if len(group) > 1:
            for inv in group:
                others = ", ".join(o.file for o in group if o is not inv)
                inv.issues.append(("DUPLICATE_INVOICE_NO", f"{number} also used in {others}"))


# ---------- output ----------

HEADER_FILL = PatternFill("solid", fgColor="1F2A44")
OK_FILL = PatternFill("solid", fgColor="DDF3E4")
CHECK_FILL = PatternFill("solid", fgColor="FDE7C7")
MONEY = "#,##0.00"


def _sheet(wb: Workbook, title: str, headers: list[str], rows: list[list], widths: list[int], first: bool = False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="center")
    for row in rows:
        ws.append(row)
        for cell in ws[ws.max_row]:
            # Text read from a PDF must stay text: "=..." would otherwise become a live formula.
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.data_type = "s"
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def _num(v: Decimal | None) -> float | None:
    return float(v) if v is not None else None


def write_outputs(invoices: list[Invoice], failed: list[tuple[str, str]], out: Path, seconds: float) -> Path:
    out.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    inv_rows = [[i.file, i.vendor, i.invoice_no, i.invoice_date, i.due_date, i.client, i.currency, len(i.lines),
                 _num(i.subtotal), _num(i.tax), _num(i.total), i.status, "; ".join(m for _, m in i.issues)]
                for i in invoices]
    ws = _sheet(wb, "Invoices", ["File", "Vendor", "Invoice No", "Date", "Due", "Client", "Currency", "Lines",
                                 "Subtotal", "Tax", "Total", "Status", "Issues"],
                inv_rows, [18, 28, 15, 12, 12, 22, 9, 7, 12, 11, 12, 9, 60], first=True)
    for row in ws.iter_rows(min_row=2):
        row[3].number_format = row[4].number_format = "yyyy-mm-dd"
        for c in row[8:11]:
            c.number_format = MONEY
        row[11].fill = CHECK_FILL if row[11].value == "CHECK" else OK_FILL
        row[11].font = Font(bold=True)

    line_rows = [[i.file, i.vendor, i.invoice_no, n, li.description, _num(li.qty), _num(li.unit_price),
                  _num(li.amount), i.currency] for i in invoices for n, li in enumerate(i.lines, start=1)]
    ws = _sheet(wb, "Line items", ["File", "Vendor", "Invoice No", "#", "Description", "Qty", "Unit price",
                                   "Amount", "Currency"], line_rows, [18, 28, 15, 5, 34, 8, 12, 12, 9])
    for row in ws.iter_rows(min_row=2):
        row[6].number_format = row[7].number_format = MONEY

    check_rows = [[i.file, i.vendor, i.invoice_no, code, msg] for i in invoices for code, msg in i.issues]
    check_rows += [[name, "", "", "READ_ERROR", err] for name, err in failed]
    _sheet(wb, "Checks", ["File", "Vendor", "Invoice No", "Check", "Details"], check_rows, [18, 28, 15, 22, 70])

    # Totals of invoices that passed every check are kept apart from the ones still waiting for a human look.
    summary: dict[tuple[str, str], list] = defaultdict(lambda: [0, Decimal(0), 0, Decimal(0)])
    for i in invoices:
        s = summary[(i.vendor, i.currency)]
        s[0] += 1
        if i.status == "CHECK":
            s[2] += 1
            s[3] += i.total or Decimal(0)
        else:
            s[1] += i.total or Decimal(0)
    sum_rows = [[v, c, n, float(ok), chk, float(pending)] for (v, c), (n, ok, chk, pending) in sorted(summary.items())]
    ws = _sheet(wb, "Summary", ["Vendor", "Currency", "Invoices", "Total, checked OK", "Need checking",
                                "Total, needs checking"], sum_rows, [30, 10, 10, 18, 14, 22])
    for row in ws.iter_rows(min_row=2):
        row[3].number_format = row[5].number_format = MONEY

    info = [["Processed at", datetime.now().strftime("%Y-%m-%d %H:%M")], ["PDF files read", len(invoices)],
            ["Files that failed to open", len(failed)], ["Invoices needing a check", sum(i.status == "CHECK" for i in invoices)],
            ["Line items", len(line_rows)], ["Run time, seconds", round(seconds, 1)]]
    _sheet(wb, "Run info", ["Metric", "Value"], info, [28, 20])

    xlsx = out / "invoices.xlsx"
    wb.save(xlsx)

    with open(out / "invoices.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["file", "vendor", "invoice_no", "invoice_date", "due_date", "client", "currency", "lines",
                    "subtotal", "tax", "total", "status", "issues"])
        w.writerows([[c.isoformat() if isinstance(c, date) else c for c in r] for r in inv_rows])
    with open(out / "line_items.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["file", "vendor", "invoice_no", "line", "description", "qty", "unit_price", "amount", "currency"])
        w.writerows(line_rows)

    def to_json(i: Invoice) -> dict:
        d = asdict(i)
        d.update(invoice_date=i.invoice_date.isoformat() if i.invoice_date else None,
                 due_date=i.due_date.isoformat() if i.due_date else None, status=i.status,
                 issues=[code for code, _ in i.issues])
        for k in ("subtotal", "tax", "total"):
            d[k] = str(d[k]) if d[k] is not None else None
        d["lines"] = [[li.description, f"{li.qty.normalize():f}" if li.qty is not None else None,
                       str(li.unit_price) if li.unit_price is not None else None,
                       str(li.amount) if li.amount is not None else None] for li in i.lines]
        return d

    (out / "invoices.json").write_text(json.dumps([to_json(i) for i in invoices], indent=2), encoding="utf-8")
    return xlsx


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--input", default="samples", type=Path, help="folder with PDF invoices")
    ap.add_argument("--output", default="output", type=Path, help="folder for the Excel/CSV results")
    args = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(message)s", datefmt="%H:%M:%S")

    started = time.perf_counter()
    invoices, failed = [], []
    files = sorted(args.input.glob("*.pdf"))
    if not files:  # a wrong --input path must not overwrite the previous results with an empty file
        sys.exit(f"No PDF files found in {args.input.resolve()}; previous results left untouched.")
    for path in files:
        try:
            inv = extract_invoice(path)
            invoices.append(inv)
            log.info("%-20s %-30s %-14s %d lines  [%s table]", inv.file, inv.vendor[:30], inv.invoice_no,
                     len(inv.lines), inv.table_mode)
        except Exception as exc:  # a broken PDF must not stop the whole batch
            failed.append((path.name, str(exc)))
            log.error("%s: %s", path.name, exc)
    if not invoices:
        sys.exit(f"None of the {len(files)} PDF files could be read; previous results left untouched.")
    validate(invoices)
    xlsx = write_outputs(invoices, failed, args.output, time.perf_counter() - started)
    checks = sum(i.status == "CHECK" for i in invoices)
    log.info("Done: %d invoices, %d need checking, %d failed -> %s", len(invoices), checks, len(failed), xlsx)


if __name__ == "__main__":
    main()
