"""Builds the Upwork portfolio cover (cover.html -> cover.png) from the real demo output.

Run extract.py first. The invoice thumbnails are rendered from the sample PDFs, and the table and
checks are read from output/invoices.json and output/invoices.xlsx.

    python portfolio/make_cover.py
"""
from __future__ import annotations

import html
import json
import shutil
import subprocess
import sys
from pathlib import Path

import pypdfium2 as pdfium
from openpyxl import load_workbook

HERE = Path(__file__).parent
ROOT = HERE.parent
ASSETS = HERE / "assets"
OUT_HTML = HERE / "cover.html"
OUT_PNG = HERE / "cover.png"
BROWSERS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
]
THUMBS = [("northwind_03.pdf", "Grid table · USD"), ("baltic_06.pdf", "Grid table · EUR"),
          ("greenleaf_05.pdf", "Text table · GBP")]
TABLE_FILES = ["northwind_01.pdf", "northwind_03.pdf", "northwind_07.pdf", "baltic_01.pdf", "baltic_06.pdf",
               "baltic_08.pdf", "greenleaf_01.pdf", "greenleaf_05.pdf", "greenleaf_08.pdf", "northwind_08.pdf"]
SYMBOL = {"USD": "$", "EUR": "€", "GBP": "£"}
SHORT = {"Northwind Office Supply Co.": "Northwind Office", "Baltic Cloud Services SIA": "Baltic Cloud",
         "Greenleaf Logistics Ltd": "Greenleaf Logistics"}

CSS = """
*{box-sizing:border-box;margin:0;padding:0}
body{width:1600px;height:1200px;background:#0E1726;color:#E8EDF5;font-family:Inter,'Segoe UI',sans-serif;padding:60px 80px;display:flex;flex-direction:column;gap:34px}
.top{display:flex;justify-content:space-between;align-items:flex-end;gap:40px}
.eyebrow{font:600 20px Inter;letter-spacing:.14em;text-transform:uppercase;color:#5EEAD4}
h1{font:800 58px/1.06 Inter;letter-spacing:-.02em;margin-top:14px;max-width:900px}
.sub{font-size:23px;color:#9FB0C8;margin-top:16px;max-width:880px;line-height:1.4}
.stats{display:grid;grid-template-columns:repeat(2,200px);gap:14px;flex-shrink:0}
.stat{background:#16233A;border:1px solid #243552;border-radius:16px;padding:16px 20px}
.stat b{display:block;font:700 38px 'JetBrains Mono',monospace;color:#fff}
.stat span{font-size:16px;color:#9FB0C8}
.grid{display:grid;grid-template-columns:430px 60px 1fr;gap:20px;flex:1;min-height:0}
.label{font:600 15px Inter;letter-spacing:.12em;text-transform:uppercase;color:#7F93B2;margin-bottom:12px}
.pdfs{position:relative;flex:1}
.pdf{position:absolute;width:370px;border-radius:10px;overflow:hidden;box-shadow:0 18px 40px rgba(0,0,0,.5);background:#fff}
.pdf img{display:block;width:100%}
.pdf i{position:absolute;right:10px;top:10px;font:600 14px Inter;font-style:normal;background:#0E1726;color:#5EEAD4;padding:5px 10px;border-radius:99px}
.p0{left:0;top:0;transform:rotate(-3deg)}.p1{left:40px;top:205px;transform:rotate(1.5deg)}.p2{left:10px;top:400px;transform:rotate(-1deg)}
.arrow{display:flex;align-items:center;justify-content:center;font:700 54px Inter;color:#5EEAD4}
.col{display:flex;flex-direction:column;min-height:0;gap:16px}
.sheet{background:#F7F9FC;color:#13203A;border-radius:20px;overflow:hidden}
.sh{display:flex;align-items:center;gap:12px;padding:14px 20px;background:#E9EEF6;font:600 17px Inter;color:#30415F}
.sh i{width:12px;height:12px;border-radius:50%;background:#1D9E75;display:inline-block}
.sh em{font-style:normal;color:#6B7A93;font-weight:500;margin-left:auto;font-size:14px}
table{width:100%;border-collapse:collapse;font-size:15px}
th{background:#1F2A44;color:#fff;text-align:left;font-weight:600;padding:9px 12px;font-size:14px}
td{padding:8px 12px;border-bottom:1px solid #E1E7F0;white-space:nowrap}
td.n{font-family:'JetBrains Mono',monospace;font-size:14px}
td.r,th.r{text-align:right}
.ok{background:#DDF3E4;color:#17663F;font-weight:700;border-radius:6px;padding:2px 8px}
.chk{background:#FDE7C7;color:#8A4B00;font-weight:700;border-radius:6px;padding:2px 8px}
.checks{background:#16233A;border:1px solid #243552;border-radius:20px;padding:16px 20px;display:grid;gap:8px;font-size:15px}
.checks b{color:#FDBA74;font:600 14px 'JetBrains Mono',monospace;margin-right:8px}
.checks span{color:#C9D5E6}
.foot{display:flex;gap:12px;flex-wrap:wrap}
.tag{font-size:17px;padding:7px 15px;border-radius:99px;background:#16233A;border:1px solid #243552;color:#C9D5E6}
"""


def render_thumbs() -> None:
    """Renders page 1 of each sample and crops it just below the totals (drops the empty bottom and footer)."""
    ASSETS.mkdir(exist_ok=True)
    for name, _ in THUMBS:
        pdf = pdfium.PdfDocument(ROOT / "samples" / name)
        img = pdf[0].render(scale=1.6).to_pil().convert("L")
        pdf.close()
        body = img.crop((0, 0, img.width, int(img.height * 0.85)))
        bbox = body.point(lambda p: 255 if p < 200 else 0).getbbox()
        bottom = min(img.height, (bbox[3] if bbox else img.height // 2) + 40)
        img.crop((0, 0, img.width, bottom)).save(ASSETS / name.replace(".pdf", ".png"))


def build_html() -> str:
    data = {d["file"]: d for d in json.loads((ROOT / "output" / "invoices.json").read_text(encoding="utf-8"))}
    wb = load_workbook(ROOT / "output" / "invoices.xlsx", read_only=True)
    checks = [r for r in wb["Checks"].iter_rows(min_row=2, values_only=True)]
    total_fields = (ROOT / "output" / "accuracy.txt").read_text(encoding="utf-8").splitlines()[1]
    fields_pct = total_fields.split("(")[-1].rstrip(")").replace(".0%", "%")
    caught = (ROOT / "output" / "accuracy.txt").read_text(encoding="utf-8").splitlines()[3].split()[2]

    thumbs = "".join(f'<div class="pdf p{i}"><img src="assets/{n.replace(".pdf", ".png")}"><i>{html.escape(t)}</i></div>'
                     for i, (n, t) in enumerate(THUMBS))
    rows = []
    for f in TABLE_FILES:
        d = data[f]
        status = '<span class="chk">CHECK</span>' if d["status"] == "CHECK" else '<span class="ok">OK</span>'
        total = f'{SYMBOL[d["currency"]]}{float(d["total"]):,.2f}'
        rows.append(f'<tr><td>{html.escape(SHORT.get(d["vendor"], d["vendor"]))}</td><td class="n">{d["invoice_no"]}</td>'
                    f'<td class="n">{d["invoice_date"]}</td><td class="n r">{total}</td><td>{status}</td></tr>')
    seen, check_items = set(), []
    for file, _, number, code, msg in checks:
        if code in seen:
            continue
        seen.add(code)
        check_items.append(f'<div><b>{code}</b><span>{html.escape(number)} — {html.escape(msg)}</span></div>')

    return f"""<!doctype html><html><head><meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;700&display=swap">
<style>{CSS}</style></head><body>
<div class="top">
  <div>
    <div class="eyebrow">PDF data extraction · Python</div>
    <h1>Invoices in any layout → one checked Excel file</h1>
    <p class="sub">Pulls header fields and line items from vendor PDFs in any layout, currency and date format, and flags every invoice whose numbers don't add up.</p>
  </div>
  <div class="stats">
    <div class="stat"><b>{len(data)}</b><span>PDF invoices read</span></div>
    <div class="stat"><b>3</b><span>different layouts</span></div>
    <div class="stat"><b>{fields_pct}</b><span>fields correct (test set)</span></div>
    <div class="stat"><b>{caught}</b><span>planted errors caught</span></div>
  </div>
</div>
<div class="grid">
  <div class="col"><div class="label">Input: vendor PDFs</div><div class="pdfs">{thumbs}</div></div>
  <div class="arrow">→</div>
  <div class="col">
    <div class="label">Output: invoices.xlsx</div>
    <div class="sheet">
      <div class="sh"><i></i>Invoices<em>+ Line items · Checks · Summary</em></div>
      <table><thead><tr><th>Vendor</th><th>Invoice No</th><th>Date</th><th class="r">Total</th><th>Status</th></tr></thead>
      <tbody>{''.join(rows)}</tbody></table>
    </div>
    <div class="checks">{''.join(check_items)}</div>
  </div>
</div>
<div class="foot"><span class="tag">Python</span><span class="tag">pdfplumber</span><span class="tag">Layout-aware parsing</span><span class="tag">Grid &amp; text tables</span><span class="tag">Validation checks</span><span class="tag">Excel / CSV export</span></div>
</body></html>"""


def render_png() -> None:
    browser = next((b for b in BROWSERS if Path(b).exists()), None)
    if not browser:
        sys.exit("No Edge/Chrome found to render the PNG; open cover.html and take a screenshot.")
    profile = HERE / ".render-profile"
    subprocess.run(
        [browser, "--headless=new", "--disable-gpu", "--hide-scrollbars", "--allow-file-access-from-files",
         f"--user-data-dir={profile}", "--window-size=1600,1200", "--virtual-time-budget=4000",
         f"--screenshot={OUT_PNG}", OUT_HTML.as_uri()],
        check=True, timeout=120,
    )
    shutil.rmtree(profile, ignore_errors=True)


if __name__ == "__main__":
    render_thumbs()
    OUT_HTML.write_text(build_html(), encoding="utf-8")
    render_png()
    print(f"Saved {OUT_HTML}\nSaved {OUT_PNG}")
