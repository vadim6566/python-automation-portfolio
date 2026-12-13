"""Build the portfolio from a completed AJAX run and matching comparison."""
import re
from html import escape
from pathlib import Path

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
OUT = ROOT / "output"

CSS = """
*{box-sizing:border-box;margin:0}
body{background:#0e1726;color:#edf3ff;font:22px 'Segoe UI',sans-serif;
width:1600px;height:1200px;padding:64px 78px;display:flex;flex-direction:column;
justify-content:space-between}
header,section,footer,.bar,article>div{display:flex;align-items:center;justify-content:space-between}
small{font-size:19px;font-weight:600;letter-spacing:3px;text-transform:uppercase;color:#5eead4}
h1{font-size:68px;line-height:1.08;letter-spacing:-2px;margin:17px 0}
strong{color:#5eead4}
p,aside{color:#afbed5}
aside{display:grid;grid-template-columns:repeat(2,210px);gap:14px;font-size:19px}
aside div,section{background:#16233a;border:1px solid #2b3d58;border-radius:18px;padding:16px 24px}
b{display:block;color:white;font:700 40px Consolas,monospace}
section{padding:24px 32px;gap:40px}
section>div:first-child{width:375px}
section h2{font-size:29px;margin-bottom:5px}
section p{font-size:19px}
section>div:last-child{flex:1}
.bar{gap:20px;font-size:21px}
.bar+.bar{margin-top:16px}
.bar span{width:225px}
.bar b{font-size:27px;width:75px;text-align:right}
.bar i{flex:1;background:#304361;height:15px;border-radius:6px;overflow:hidden}
.bar u{display:block;background:#9eb0ca;height:100%}
.bar:last-child u{background:#5eead4}
article{background:#f7f9fc;color:#17233c;border-radius:19px;overflow:hidden}
article>div{padding:0 25px;height:62px;background:#e6edf7;font-weight:600}
article span{color:#526783;font-weight:400;font-size:18px}
table{width:100%;border-collapse:collapse;table-layout:fixed;font-size:20px}
th,td{text-align:left;padding:0 24px;height:49px;white-space:nowrap;overflow:hidden;
text-overflow:ellipsis;border-bottom:1px solid #dfe6f0}
th{background:#1f2a44;color:white;font-size:18px}
th:first-child{width:36%}
th:nth-child(2){width:17%}
th:nth-child(3){width:15%}
th:nth-child(n+4),td:nth-child(n+4){text-align:right}
td:nth-child(n+4){font:20px Consolas,monospace}
td:last-child{color:#087b65;font:22px 'Segoe UI Symbol'}
footer{gap:16px;justify-content:flex-start}
footer span{border:1px solid #31425e;border-radius:28px;padding:9px 23px;color:#c2d1e8;font-size:19px}
"""


def render(markup):
    source = HERE / "cover.html"
    source.write_text(markup, encoding="utf-8")
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel="msedge", headless=True)
        page = browser.new_page(viewport={"width": 1600, "height": 1200})
        page.goto(source.as_uri())
        if page.evaluate("""() => document.documentElement.scrollHeight > 1200 ||
            [...document.querySelectorAll('td,th')].some(c => c.scrollWidth > c.clientWidth)"""):
            raise ValueError("Cover content overflows")
        png = page.screenshot(path=HERE / "cover.png")
        browser.close()
    if len(png) <= 50 * 1024 or png[16:24] != bytes.fromhex("00000640000004b0"):
        raise ValueError("Check PNG dimensions and size")
    print(f"cover.png: 1600 x 1200, {len(png):,} bytes")


def main():
    book = load_workbook(OUT / "products.xlsx", read_only=True)
    info = dict(book["Run info"].values)
    rows = list(book["Products"].iter_rows(min_row=2, values_only=True))
    groups = list(book["Summary"].iter_rows(min_row=2, values_only=True))
    book.close()
    report = (OUT / "static_vs_js.txt").read_text(encoding="utf-8")
    match = re.search(r"^Total \| (\d+) \| (\d+)$", report, re.M)
    n, k = len(rows), len(groups)
    failures, seconds = info["Failures"], info["Duration (s)"]
    if (info["Mode"] != "ajax" or info["Limit"] != "All" or failures
            or info["Start time"] not in report or not match or int(match[2]) != n
            or n != info["Products"] or sum(g[2] for g in groups) != n):
        raise SystemExit("Run the full AJAX scrape and comparison first.")
    static = int(match[1])
    stats = [(n, "Products"), (k, "Subcategories"), (failures, "Failures"), (f"{seconds} s", "Run time")]
    cards = "".join(f"<div><b>{value}</b>{label}</div>" for value, label in stats)
    bars = "".join(
        f"<div class='bar'><span>{label}</span><i><u style='width:{100*x/max(n,static)}%'></u></i>"
        f"<b>{x}</b></div>" for label, x in [("Static HTML", static), ("Playwright", n)]
    )
    sample = {}
    for category, sub, *_ in groups:
        for row in rows:
            if row[:2] == (category, sub) and len(row[2]) <= 35:
                sample.setdefault(row[2], row)
            if sum(r[:2] == (category, sub) for r in sample.values()) >= 3:
                break
    table = "".join(
        f"<tr><td>{escape(title)}</td><td>{escape(cat)}</td><td>{escape(sub)}</td>"
        f"<td>{price:,.2f}</td><td>{reviews}</td><td>{'★'*stars}</td></tr>"
        for cat, sub, title, price, _, reviews, stars, _ in list(sample.values())[:9]
    )
    render(f"""<!doctype html><html lang="en"><meta charset="utf-8"><style>{CSS}</style>
    <body><header><div><small>Python automation &nbsp; / &nbsp; Web scraping</small>
    <h1>JavaScript-rendered shop<br><strong>→ clean Excel</strong></h1>
    <p>AJAX pagination and infinite scroll with Playwright</p></div><aside>{cards}</aside></header>
    <section><div><h2>Products found</h2><p>Initial HTML vs. all AJAX pages</p></div>
    <div>{bars}</div></section>
    <article><div>products.xlsx &nbsp; / &nbsp; Products<span>Sample rows &nbsp; · &nbsp; Summary &nbsp; · &nbsp; Run info</span></div>
    <table><tr><th>Title</th><th>Category</th><th>Subcategory</th><th>Price (USD)</th>
    <th>Reviews</th><th>Stars</th></tr>{table}</table></article>
    <footer><span>Python</span><span>Playwright</span><span>Chromium</span>
    <span>URL deduplication</span><span>Excel + CSV</span></footer></body></html>""")

    result = f"""![Cover](portfolio/cover.png)

Full AJAX run on Web Scraper’s public practice shop.

| Metric | Value |
|---|---:|
| Products in initial HTML | {static} |
| Products with Playwright | {n} |
| Subcategories | {k} |
| AJAX listing pages | {info['Pages visited']} |
| Product pages opened | {info['Detail pages']} |
| Failures | {failures} |
| Run time | {seconds} s |

[Comparison by subcategory](output/static_vs_js.txt)"""
    readme = ROOT / "README.md"
    before, rest = readme.read_text(encoding="utf-8").split("<!-- results -->")
    after = rest.split("<!-- /results -->")[1]
    readme.write_text(f"{before}<!-- results -->\n{result}\n<!-- /results -->{after}", encoding="utf-8")

    title = f"JavaScript Shop Scraper with Playwright — {n} Products to Excel"
    description = f"""Goal — Collect the full catalog from a shop that loads products with JavaScript.
Solution — I built a Python scraper with Playwright for AJAX pagination and infinite scroll. It opens every product page, removes duplicates and exports Excel and CSV files.
Result — The full AJAX run collected {n} products across {k} subcategories in {seconds} seconds with {failures} failures. A static HTML parser found {static} products.
Demo on a public scraping test site."""
    if len(title) > 70 or len(description) > 550:
        raise ValueError("Upwork text too long")
    entry = HERE / "upwork-entry.md"
    if not entry.exists():  # private notes, not in the public repo: the cover and README are already done
        print(f"Upwork title {len(title)}, description {len(description)} characters (no upwork-entry.md to update)")
        return
    original = entry.read_text(encoding="utf-8")
    for start, end, value in [("Project title", "Your role", title),
                              ("Project description", "Skills", description)]:
        left, rest = original.split(f"**{start}**")
        right = rest.split(f"**{end}**")[1]
        original = f"{left}**{start}**\n\n{value}\n\n**{end}**{right}"
    entry.write_text(original, encoding="utf-8")
    print(f"Upwork title {len(title)}, description {len(description)} characters")


if __name__ == "__main__":
    main()
