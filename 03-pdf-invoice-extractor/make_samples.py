"""Generates sample invoice PDFs in three different vendor layouts, plus ground_truth.json.

The vendors, clients and numbers are fictional. A few invoices contain deliberate problems
(a duplicate invoice number, a wrong line amount, a wrong total) so the extractor's checks
have something real to catch.

    python make_samples.py        # -> samples/*.pdf and samples/ground_truth.json
"""
from __future__ import annotations

import json
import random
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from reportlab.lib.colors import HexColor, white
from reportlab.lib.pagesizes import A4, LETTER
from reportlab.pdfgen.canvas import Canvas

HERE = Path(__file__).parent
OUT = HERE / "samples"
CENT = Decimal("0.01")
MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]
PER_VENDOR = 8


def money(x) -> Decimal:
    return Decimal(x).quantize(CENT, ROUND_HALF_UP)


CLIENTS = ["Acme Retail Group", "Bluefin Analytics", "Harborview Dental", "Pinecrest Hotels",
           "Summit Legal LLP", "Orchard Foods", "Copperline Studios", "Westbrook Clinics"]

VENDORS = {
    "northwind": {
        "name": "Northwind Office Supply Co.",
        "address": ["1450 Harbor Blvd, Suite 210", "Oakland, CA 94607, USA"],
        "currency": "USD", "tax_rate": Decimal("0.0825"), "prefix": "NW-2026-", "start": 401,
        "items": [("Printer paper A4, 5-ream box", "18.40", "int"), ("Ballpoint pens, pack of 50", "9.95", "int"),
                  ("Laser toner cartridge, black", "54.00", "int"), ("Desk organizer set", "23.50", "int"),
                  ("Sticky notes 3x3, 12 pads", "7.80", "int"), ("Ergonomic office chair", "189.00", "int"),
                  ("Whiteboard markers, 8 colors", "11.25", "int"), ("Shipping & handling", "15.00", "one")],
    },
    "baltic": {
        "name": "Baltic Cloud Services SIA",
        "address": ["Brivibas iela 88", "Riga, LV-1011, Latvia"],
        "currency": "EUR", "tax_rate": Decimal("0.21"), "prefix": "BCS-", "start": 1180,
        "items": [("Cloud server S2, monthly", "39.00", "int"), ("Managed backup 500 GB", "24.50", "int"),
                  ("SSL certificate, 1 year", "59.00", "one"), ("DevOps support, hours", "45.00", "hours"),
                  ("Domain renewal", "18.00", "int"), ("Load balancer, monthly", "29.00", "int"),
                  ("Monitoring and alerts", "12.00", "int")],
    },
    "greenleaf": {
        "name": "Greenleaf Logistics Ltd",
        "address": ["12 Wharf Road", "Bristol BS1 4RN, United Kingdom"],
        "currency": "GBP", "tax_rate": Decimal("0.20"), "prefix": "GL/26/", "start": 95,
        "items": [("Pallet storage, per week", "6.50", "int"), ("Same-day courier, Bristol", "38.00", "int"),
                  ("Freight UK-EU, per pallet", "145.00", "int"), ("Customs documentation", "55.00", "one"),
                  ("Fuel surcharge", "22.40", "one"), ("Packing materials", "14.75", "int"),
                  ("Insurance cover, per shipment", "9.90", "int")],
    },
}


@dataclass
class Line:
    description: str
    qty: Decimal
    unit_price: Decimal
    amount: Decimal


@dataclass
class Invoice:
    file: str
    vendor_key: str
    invoice_no: str
    invoice_date: date
    due_date: date
    client: str
    lines: list[Line]
    subtotal: Decimal = Decimal(0)
    tax: Decimal = Decimal(0)
    total: Decimal = Decimal(0)
    expected_issues: list[str] = field(default_factory=list)

    @property
    def vendor(self) -> dict:
        return VENDORS[self.vendor_key]


# ---------- number / date formats per vendor ----------

def fmt_amount(v: Decimal, key: str, symbol: bool = True) -> str:
    if key == "northwind":
        return f"${v:,.2f}" if symbol else f"{v:,.2f}"
    if key == "baltic":  # European style: 1 234,50 €
        s = f"{v:,.2f}".replace(",", " ").replace(".", ",")
        return f"{s} €" if symbol else s
    return f"£{v:,.2f}" if symbol else f"{v:,.2f}"


def fmt_qty(q: Decimal, key: str) -> str:
    s = f"{q.normalize():f}"
    return s.replace(".", ",") if key == "baltic" else s


def fmt_date(d: date, key: str) -> str:
    if key == "northwind":
        return f"{d:%m/%d/%Y}"
    if key == "baltic":
        return d.isoformat()
    return f"{d.day} {MONTHS[d.month - 1]} {d.year}"


# ---------- build the invoice data ----------

def build_invoices(rng: random.Random) -> list[Invoice]:
    invoices: list[Invoice] = []
    for key, v in VENDORS.items():
        for i in range(PER_VENDOR):
            d = date(2026, 9, 1) + timedelta(days=rng.randint(0, 90))
            items = rng.sample(v["items"], rng.randint(2, min(6, len(v["items"]))))
            lines = []
            for desc, price, kind in items:
                qty = (Decimal(1) if kind == "one"
                       else Decimal(rng.choice(["1.5", "2", "3.5", "4", "6", "7.5"])) if kind == "hours"
                       else Decimal(rng.randint(1, 24)))
                unit = Decimal(price)
                lines.append(Line(desc, qty, unit, money(qty * unit)))
            inv = Invoice(
                file=f"{key}_{i + 1:02d}.pdf", vendor_key=key,
                invoice_no=f"{v['prefix']}{v['start'] + i:04d}" if key != "baltic" else f"{v['prefix']}{v['start'] + i}",
                invoice_date=d, due_date=d + timedelta(days=30 if key != "baltic" else 14),
                client=rng.choice(CLIENTS), lines=lines,
            )
            invoices.append(inv)

    by_file = {inv.file: inv for inv in invoices}
    # Deliberate problems the checks must catch:
    # 1) the vendor re-used an invoice number
    by_file["northwind_07.pdf"].invoice_no = by_file["northwind_03.pdf"].invoice_no
    by_file["northwind_07.pdf"].expected_issues.append("DUPLICATE_INVOICE_NO")
    by_file["northwind_03.pdf"].expected_issues.append("DUPLICATE_INVOICE_NO")
    # 2) one line amount does not equal qty x unit price
    bad_line = by_file["baltic_06.pdf"].lines[0]
    bad_line.amount += Decimal("0.50")
    by_file["baltic_06.pdf"].expected_issues.append("LINE_MATH")

    for inv in invoices:
        inv.subtotal = sum((l.amount for l in inv.lines), Decimal(0))
        inv.tax = money(inv.subtotal * inv.vendor["tax_rate"])
        inv.total = inv.subtotal + inv.tax
    # 3) the printed total is wrong
    by_file["greenleaf_05.pdf"].total += Decimal("10.00")
    by_file["greenleaf_05.pdf"].expected_issues.append("TOTAL_MISMATCH")
    return invoices


# ---------- drawing: three different layouts ----------

def draw_northwind(c: Canvas, inv: Invoice) -> None:
    v, k = inv.vendor, inv.vendor_key
    w, h = LETTER
    c.setFont("Helvetica-Bold", 18); c.drawString(50, h - 60, v["name"])
    c.setFont("Helvetica", 9)
    for n, line in enumerate(v["address"]):
        c.drawString(50, h - 76 - n * 12, line)
    c.setFont("Helvetica-Bold", 26); c.drawRightString(w - 50, h - 64, "INVOICE")
    c.setFont("Helvetica", 10)
    c.drawString(390, h - 100, f"Invoice No.: {inv.invoice_no}")
    c.drawString(390, h - 114, f"Invoice Date: {fmt_date(inv.invoice_date, k)}")
    c.drawString(390, h - 128, f"Due Date: {fmt_date(inv.due_date, k)}")
    c.drawString(50, h - 150, f"Bill To: {inv.client}")
    c.drawString(50, h - 164, "Attn: Accounts Payable")

    cols = [50, 330, 400, 480, w - 50]
    top, row = h - 200, 20
    c.setFillColor(HexColor("#E8ECF2")); c.rect(cols[0], top - row, cols[-1] - cols[0], row, fill=1, stroke=0)
    c.setFillColor(HexColor("#000000"))
    c.setFont("Helvetica-Bold", 10)
    c.drawString(cols[0] + 6, top - 14, "Description")
    for x, label in zip(cols[2:], ["Qty", "Unit Price", "Amount"]):
        c.drawRightString(x - 6, top - 14, label)
    c.setFont("Helvetica", 10)
    for n, l in enumerate(inv.lines, start=1):
        y = top - row * n - 14
        c.drawString(cols[0] + 6, y, l.description)
        c.drawRightString(cols[2] - 6, y, fmt_qty(l.qty, k))
        c.drawRightString(cols[3] - 6, y, fmt_amount(l.unit_price, k))
        c.drawRightString(cols[4] - 6, y, fmt_amount(l.amount, k))
    bottom = top - row * (len(inv.lines) + 1)
    c.setStrokeColor(HexColor("#9AA5B5")); c.setLineWidth(0.6)
    for n in range(len(inv.lines) + 2):
        c.line(cols[0], top - row * n, cols[-1], top - row * n)
    for x in cols:
        c.line(x, top, x, bottom)

    rate = f"{(v['tax_rate'] * 100).normalize():f}"
    y = bottom - 24
    for label, value, bold in [("Subtotal", inv.subtotal, False), (f"Sales Tax ({rate}%)", inv.tax, False),
                               ("Total", inv.total, True)]:
        c.setFont("Helvetica-Bold" if bold else "Helvetica", 11 if bold else 10)
        c.drawRightString(470, y, label)
        c.drawRightString(w - 56, y, fmt_amount(value, k))
        y -= 16
    c.setFont("Helvetica-Oblique", 9)
    c.drawString(50, 60, "Thank you for your business. Payment terms: Net 30.")


def draw_baltic(c: Canvas, inv: Invoice) -> None:
    v, k = inv.vendor, inv.vendor_key
    w, h = A4
    c.setFont("Helvetica-Bold", 16); c.drawString(40, h - 52, v["name"])
    c.setFont("Helvetica", 9)
    for n, line in enumerate(v["address"]):
        c.drawString(40, h - 67 - n * 11, line)
    c.setFont("Helvetica-Bold", 22); c.drawRightString(w - 40, h - 54, "INVOICE")
    c.setFont("Helvetica", 10)
    left = [f"Invoice # {inv.invoice_no}", f"Date: {fmt_date(inv.invoice_date, k)}",
            f"Due date: {fmt_date(inv.due_date, k)}"]
    right = [f"Customer: {inv.client}", "Payment: bank transfer", "Currency: EUR"]
    for n, (a, b) in enumerate(zip(left, right)):
        c.drawString(40, h - 120 - n * 15, a)
        c.drawString(330, h - 120 - n * 15, b)

    cols = [40, 320, 380, 460, w - 40]
    top, row = h - 190, 19
    c.setFillColor(HexColor("#1F3A5F")); c.rect(cols[0], top - row, cols[-1] - cols[0], row, fill=1, stroke=0)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 10)
    c.drawString(cols[0] + 6, top - 13, "Item")
    for x, label in zip(cols[2:], ["Qty", "Rate", "Net"]):
        c.drawRightString(x - 6, top - 13, label)
    c.setFillColor(HexColor("#000000")); c.setFont("Helvetica", 10)
    for n, l in enumerate(inv.lines, start=1):
        y = top - row * n - 13
        c.drawString(cols[0] + 6, y, l.description)
        c.drawRightString(cols[2] - 6, y, fmt_qty(l.qty, k))
        c.drawRightString(cols[3] - 6, y, fmt_amount(l.unit_price, k, symbol=False))
        c.drawRightString(cols[4] - 6, y, fmt_amount(l.amount, k, symbol=False))
    bottom = top - row * (len(inv.lines) + 1)
    c.setStrokeColor(HexColor("#B8C2D0")); c.setLineWidth(0.5)
    for n in range(len(inv.lines) + 2):
        c.line(cols[0], top - row * n, cols[-1], top - row * n)
    for x in cols:
        c.line(x, top, x, bottom)

    rate = f"{(v['tax_rate'] * 100).normalize():f}"
    y = bottom - 26
    for label, value, bold in [("Net total", inv.subtotal, False), (f"VAT {rate}%", inv.tax, False),
                               ("Total due", inv.total, True)]:
        c.setFont("Helvetica-Bold" if bold else "Helvetica", 11 if bold else 10)
        c.drawString(380, y, label)
        c.drawRightString(w - 46, y, fmt_amount(value, k))
        y -= 16
    c.setFont("Helvetica", 8)
    c.drawString(40, 50, "Payment by bank transfer. Please quote the invoice number in the payment reference.")


def draw_greenleaf(c: Canvas, inv: Invoice) -> None:
    v, k = inv.vendor, inv.vendor_key
    w, h = A4
    c.setFillColor(HexColor("#1D6B45")); c.setFont("Helvetica-Bold", 18); c.drawString(40, h - 56, v["name"])
    c.setFillColor(HexColor("#555555")); c.setFont("Helvetica", 9)
    c.drawString(40, h - 70, "Freight · Storage · Customs")
    for n, line in enumerate(v["address"]):
        c.drawString(40, h - 84 - n * 11, line)
    c.setFillColor(HexColor("#000000")); c.setFont("Helvetica", 10)
    c.drawString(360, h - 56, f"Inv. Ref: {inv.invoice_no}")
    c.drawString(360, h - 70, f"Date: {fmt_date(inv.invoice_date, k)}")
    c.drawString(360, h - 84, f"Payment due: {fmt_date(inv.due_date, k)}")
    c.setFont("Helvetica-Bold", 11); c.drawString(40, h - 135, f"Invoice to: {inv.client}")

    # No grid here: a plain text table, like many real invoices.
    top = h - 180
    c.setFont("Helvetica-Bold", 10)
    c.drawString(40, top, "Service")
    c.drawRightString(360, top, "Units")
    c.drawRightString(450, top, "Price")
    c.drawRightString(w - 40, top, "Line Total")
    c.setStrokeColor(HexColor("#1D6B45")); c.setLineWidth(1)
    c.line(40, top - 6, w - 40, top - 6)
    c.setFont("Helvetica", 10)
    y = top - 22
    for l in inv.lines:
        c.drawString(40, y, l.description)
        c.drawRightString(360, y, fmt_qty(l.qty, k))
        c.drawRightString(450, y, fmt_amount(l.unit_price, k))
        c.drawRightString(w - 40, y, fmt_amount(l.amount, k))
        y -= 18
    c.line(40, y + 8, w - 40, y + 8)

    rate = f"{(v['tax_rate'] * 100).normalize():f}"
    y -= 14
    for label, value, bold in [("Net", inv.subtotal, False), (f"VAT @ {rate}%", inv.tax, False),
                               ("Amount Due", inv.total, True)]:
        c.setFont("Helvetica-Bold" if bold else "Helvetica", 11 if bold else 10)
        c.drawString(380, y, label)
        c.drawRightString(w - 40, y, fmt_amount(value, k))
        y -= 16
    c.setFont("Helvetica", 8)
    c.drawString(40, 50, "All services are provided under our standard terms of carriage.")


DRAW = {"northwind": (draw_northwind, LETTER), "baltic": (draw_baltic, A4), "greenleaf": (draw_greenleaf, A4)}


def main() -> None:
    OUT.mkdir(exist_ok=True)
    for old in OUT.glob("*.pdf"):
        old.unlink()
    invoices = build_invoices(random.Random(2026))
    truth = []
    for inv in invoices:
        draw, size = DRAW[inv.vendor_key]
        c = Canvas(str(OUT / inv.file), pagesize=size)
        c.setTitle(f"Invoice {inv.invoice_no}")
        draw(c, inv)
        c.showPage()
        c.save()
        truth.append({
            "file": inv.file, "vendor": inv.vendor["name"], "invoice_no": inv.invoice_no,
            "invoice_date": inv.invoice_date.isoformat(), "due_date": inv.due_date.isoformat(),
            "client": inv.client, "currency": inv.vendor["currency"],
            "subtotal": str(inv.subtotal), "tax": str(inv.tax), "total": str(inv.total),
            "lines": [[l.description, f"{l.qty.normalize():f}", str(l.unit_price), str(l.amount)] for l in inv.lines],
            "expected_issues": sorted(inv.expected_issues),
        })
    (OUT / "ground_truth.json").write_text(json.dumps(truth, indent=2), encoding="utf-8")
    print(f"Wrote {len(invoices)} invoices to {OUT}")


if __name__ == "__main__":
    main()
