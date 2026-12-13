"""Compare initial HTML product links with a complete AJAX CSV."""
import csv
import json
import time
from collections import Counter
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook

from scraper import DELAY, LINK, OUT, ROOT


def main():
    book = load_workbook(OUT / "products.xlsx", read_only=True)
    info = dict(book["Run info"].values)
    book.close()
    if info["Mode"] != "ajax" or info["Limit"] != "All" or info["Failures"]:
        raise SystemExit("Run python scraper.py without a limit first.")
    with (OUT / "products.csv").open(encoding="utf-8-sig", newline="") as file:
        rows = list(csv.DictReader(file))
    counts = Counter((r["Category"], r["Subcategory"]) for r in rows)
    menu = json.loads((OUT / "listings.json").read_text(encoding="utf-8"))
    if set(counts) != {(c, s) for c, s, _ in menu} or len({r["URL"] for r in rows}) != info["Products"]:
        raise SystemExit("CSV, workbook and listing URLs disagree.")
    lines = ["Listing | Static HTML | Playwright"]
    static = set()
    with requests.Session() as session:
        for category, subcategory, url in menu:
            if not url.startswith(ROOT + "ajax/"):
                raise ValueError(url)
            for attempt in range(3):
                time.sleep(DELAY)
                try:
                    response = session.get(url, timeout=20)
                    response.raise_for_status()
                    break
                except requests.Timeout:
                    if attempt == 2:
                        raise
            soup = BeautifulSoup(response.content, "html.parser")
            if not soup.select_one("button") or subcategory.lower() not in soup.get_text().lower():
                raise RuntimeError(f"Unrecognized listing HTML at {url}")
            links = {urljoin(url, a["href"]) for a in soup.select(LINK)}
            static.update(links)
            lines.append(f"{category} / {subcategory} | {len(links)} | {counts[category, subcategory]}")
    lines.extend([f"Total | {len(static)} | {len(rows)}", "",
                  "Static HTML counts unique product links in one GET per listing.",
                  "Playwright counts unique products across all AJAX pages.",
                  f"Run started {info['Start time']}"])
    report = "\n".join(lines) + "\n"
    print(report, end="")
    (OUT / "static_vs_js.txt").write_text(report, encoding="utf-8")


if __name__ == "__main__":
    main()
