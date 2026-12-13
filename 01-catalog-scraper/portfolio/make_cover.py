"""Builds the Upwork portfolio cover (cover.html -> cover.png) from the real scraper output.

    python portfolio/make_cover.py
"""
from __future__ import annotations

import html
import shutil
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).parent
XLSX = HERE.parent / "output" / "products.xlsx"
OUT_HTML = HERE / "cover.html"
OUT_PNG = HERE / "cover.png"
BROWSERS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
]


def load_data():
    wb = load_workbook(XLSX, read_only=True)
    products = list(wb["Products"].iter_rows(min_row=2, values_only=True))
    summary = [r for r in wb["Summary by category"].iter_rows(min_row=2, values_only=True) if r[0] != "TOTAL"]
    info = {k: v for k, v in wb["Run info"].iter_rows(values_only=True)}
    return products, summary, info


def build_html(products, summary, info) -> str:
    sample = sorted((r for r in products if r[3] is not None), key=lambda r: (-r[3], -r[2]))[:12]  # best rated, then priciest
    top = summary[:12]
    max_count = max(r[1] for r in top)

    rows = "\n".join(
        f"<tr><td class='t'>{html.escape(r[0])}</td><td>{html.escape(r[1])}</td>"
        f"<td class='n'>£{r[2]:.2f}</td><td class='n'>{'★' * r[3]}</td><td class='n'>{r[4]}</td></tr>"
        for r in sample
    )
    bars = "\n".join(
        f"<div class='bar'><span class='bl'>{html.escape(r[0])}</span>"
        f"<span class='bt'><i style='width:{r[1] / max_count * 100:.0f}%'></i></span>"
        f"<span class='bv'>{r[1]}</span></div>"
        for r in top
    )
    return f"""<!doctype html><html><head><meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500&display=swap">
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{width:1600px;height:1200px;background:#0E1726;color:#E8EDF5;font-family:Inter,'Segoe UI',sans-serif;padding:72px 80px;display:flex;flex-direction:column;gap:40px}}
.top{{display:flex;justify-content:space-between;align-items:flex-end;gap:40px}}
.eyebrow{{font:600 20px Inter;letter-spacing:.14em;text-transform:uppercase;color:#5EEAD4}}
h1{{font:800 64px/1.05 Inter;letter-spacing:-.02em;margin-top:14px;max-width:900px}}
.sub{{font-size:24px;color:#9FB0C8;margin-top:16px;max-width:860px;line-height:1.4}}
.stats{{display:grid;grid-template-columns:repeat(2,200px);gap:14px}}
.stat{{background:#16233A;border:1px solid #243552;border-radius:16px;padding:18px 20px}}
.stat b{{display:block;font:700 40px 'JetBrains Mono',monospace;color:#fff}}
.stat span{{font-size:17px;color:#9FB0C8}}
.grid{{display:grid;grid-template-columns:1fr 430px;gap:28px;flex:1;min-height:0}}
.panel{{background:#F7F9FC;color:#13203A;border-radius:20px;overflow:hidden;display:flex;flex-direction:column}}
.ph{{display:flex;align-items:center;gap:12px;padding:16px 22px;background:#E9EEF6;font:600 18px Inter;color:#30415F}}
.ph i{{width:12px;height:12px;border-radius:50%;background:#1D9E75;display:inline-block}}
.ph em{{font-style:normal;color:#6B7A93;font-weight:500;margin-left:auto;font-size:16px}}
table{{width:100%;border-collapse:collapse;font-size:18px}}
th{{background:#1F2A44;color:#fff;text-align:left;font-weight:600;padding:12px 16px;font-size:16px}}
td{{padding:12px 16px;border-bottom:1px solid #E1E7F0;white-space:nowrap}}
td.t{{max-width:420px;overflow:hidden;text-overflow:ellipsis}}
td.n{{font-family:'JetBrains Mono',monospace;font-size:16px}}
td.n:nth-child(4){{color:#D08A00;letter-spacing:2px}}
.bars{{padding:22px;display:grid;gap:16px}}
.bar{{display:grid;grid-template-columns:130px 1fr 44px;align-items:center;gap:12px;font-size:17px}}
.bl{{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#30415F}}
.bt{{height:16px;background:#E1E7F0;border-radius:8px;overflow:hidden}}
.bt i{{display:block;height:100%;background:#1D9E75;border-radius:8px}}
.bv{{font-family:'JetBrains Mono',monospace;text-align:right;color:#13203A}}
.files{{margin-top:auto;padding:20px 22px;border-top:1px solid #E1E7F0;display:grid;gap:10px;font:500 17px 'JetBrains Mono',monospace;color:#30415F}}
.files div::before{{content:"\\2193  ";color:#1D9E75}}
.foot{{display:flex;gap:14px;flex-wrap:wrap}}
.tag{{font-size:18px;padding:8px 16px;border-radius:99px;background:#16233A;border:1px solid #243552;color:#C9D5E6}}
</style></head><body>
<div class="top">
  <div>
    <div class="eyebrow">Web scraping · Python</div>
    <h1>Full product catalog → clean Excel report in one run</h1>
    <p class="sub">Crawls every listing page, opens each product, cleans prices, ratings and stock, and builds a ready-to-use workbook with a category summary.</p>
  </div>
  <div class="stats">
    <div class="stat"><b>{info['Products collected']:,}</b><span>products collected</span></div>
    <div class="stat"><b>{len(summary)}</b><span>categories</span></div>
    <div class="stat"><b>{info['Run time, seconds']:.0f}s</b><span>full run time</span></div>
    <div class="stat"><b>{info['Pages that failed']}</b><span>failed pages</span></div>
  </div>
</div>
<div class="grid">
  <div class="panel">
    <div class="ph"><i></i>products.xlsx · Products<em>{info['Products collected']:,} rows</em></div>
    <table><thead><tr><th>Title</th><th>Category</th><th>Price</th><th>Rating</th><th>Stock</th></tr></thead>
    <tbody>{rows}</tbody></table>
  </div>
  <div class="panel">
    <div class="ph"><i></i>Summary by category<em>top {len(top)}</em></div>
    <div class="bars">{bars}</div>
    <div class="files"><div>products.xlsx  (3 sheets)</div><div>products.csv</div></div>
  </div>
</div>
<div class="foot"><span class="tag">Python</span><span class="tag">Requests + BeautifulSoup</span><span class="tag">Pagination</span><span class="tag">Retries &amp; rate limiting</span><span class="tag">Excel / CSV export</span></div>
</body></html>"""


def render_png() -> None:
    browser = next((b for b in BROWSERS if Path(b).exists()), None)
    if not browser:
        sys.exit("No Edge/Chrome found to render the PNG; open cover.html and take a screenshot.")
    profile = HERE / ".render-profile"
    subprocess.run(
        [
            browser, "--headless=new", "--disable-gpu", "--hide-scrollbars",
            f"--user-data-dir={profile}", "--window-size=1600,1200",
            "--virtual-time-budget=4000", f"--screenshot={OUT_PNG}", OUT_HTML.as_uri(),
        ],
        check=True, timeout=120,
    )
    shutil.rmtree(profile, ignore_errors=True)


if __name__ == "__main__":
    OUT_HTML.write_text(build_html(*load_data()), encoding="utf-8")
    render_png()
    print(f"Saved {OUT_HTML}\nSaved {OUT_PNG}")
