"""Builds the Upwork portfolio cover (cover.html -> cover.png).

The chat panels repeat the bot's real messages and buttons (see bot.py) with sample customer data.

    python portfolio/make_cover.py
    python portfolio/make_cover.py --blur-contacts   # Project Catalog version: sample e-mails blurred
"""
from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).parent
# Upwork Project Catalog review rejects images that look like they contain contact details,
# so the catalog cover blurs the (fake) sample e-mail addresses.
BLUR_CONTACTS = "--blur-contacts" in sys.argv
SUFFIX = "-catalog" if BLUR_CONTACTS else ""
OUT_HTML = HERE / f"cover{SUFFIX}.html"
OUT_PNG = HERE / f"cover{SUFFIX}.png"
BROWSERS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
]

SHEET_ROWS = [  # sample data in the export's format
    (16, "Sophie", "🕸 Web scraping", "$100–300", "✅ Done"),
    (17, "Ethan", "📊 Google Sheets automation", "$100–300", "✅ Done"),
    (18, "Mia", "🤖 Telegram bot", "$300–1,000", "✅ Done"),
    (19, "Noah", "💬 Something else", "Not sure yet", "🚫 Spam"),
    (20, "Emma", "✨ AI integration", "$300–1,000", "✅ Done"),
    (21, "Mark", "🤖 Telegram bot", "$100–300", "✅ Done"),
    (22, "Olivia", "📊 Google Sheets automation", "Under $100", "✅ Done"),
    (23, "David", "✨ AI integration", "Over $1,000", "🟡 In progress"),
    (24, "Anna", "🕸 Web scraping", "$300–1,000", "🟡 In progress"),
    (25, "Lucas", "💬 Something else", "Not sure yet", "🆕 New"),
]

HTML = """<!doctype html><html><head><meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;700&display=swap">
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{width:1600px;height:1200px;background:#0E1726;color:#E8EDF5;font-family:Inter,'Segoe UI','Segoe UI Emoji',sans-serif;padding:60px 80px;display:flex;flex-direction:column;gap:34px}
.top{display:flex;justify-content:space-between;align-items:flex-end;gap:40px}
.eyebrow{font:600 20px Inter;letter-spacing:.14em;text-transform:uppercase;color:#5EEAD4}
h1{font:800 58px/1.06 Inter;letter-spacing:-.02em;margin-top:14px;max-width:930px}
.sub{font-size:23px;color:#9FB0C8;margin-top:16px;max-width:900px;line-height:1.4}
.stats{display:grid;grid-template-columns:repeat(2,190px);gap:14px;flex-shrink:0}
.stat{background:#16233A;border:1px solid #243552;border-radius:16px;padding:16px 20px}
.stat b{display:block;font:700 38px 'JetBrains Mono',monospace;color:#fff}
.stat span{font-size:16px;color:#9FB0C8}
.grid{display:grid;grid-template-columns:420px 420px 1fr;gap:30px;flex:1;min-height:0}
.label{font:600 15px Inter;letter-spacing:.12em;text-transform:uppercase;color:#7F93B2;margin-bottom:12px}
.col{display:flex;flex-direction:column;min-height:0}
.phone{flex:1;background:#0E1621;border:1px solid #243552;border-radius:22px;overflow:hidden;display:flex;flex-direction:column}
.tgh{display:flex;align-items:center;gap:12px;padding:14px 18px;background:#17212B;border-bottom:1px solid #0B121A}
.av{width:38px;height:38px;border-radius:50%;background:#4FAE4E;display:grid;place-items:center;font:700 15px Inter;color:#fff}
.tgh b{display:block;font:600 17px Inter}.tgh span{font-size:14px;color:#6D7F8F}
.chat{flex:1;padding:16px 14px;display:flex;flex-direction:column;justify-content:flex-end;gap:8px;font-size:16px;line-height:1.38}
.m{max-width:88%;padding:9px 13px;border-radius:14px;background:#182533;align-self:flex-start;color:#E9EEF3}
.m.me{background:#2B5278;align-self:flex-end}
.m small{display:block;text-align:right;font-size:12px;color:#6D8BA7;margin-top:2px}
.m b{font-weight:600}
.kb{display:grid;gap:5px;max-width:88%;width:88%}
.kb.r3{grid-template-columns:repeat(3,1fr)}.kb.r2{grid-template-columns:2fr 1fr 1fr}
.kb div{background:#1E2C3A;border-radius:9px;padding:8px 6px;text-align:center;font:500 14.5px Inter;color:#E9EEF3;white-space:nowrap}
.link{color:#6AB3F3}
.sheet{flex:1;background:#F7F9FC;color:#13203A;border-radius:22px;overflow:hidden;display:flex;flex-direction:column}
.sh{display:flex;align-items:center;gap:12px;padding:16px 22px;background:#E9EEF6;font:600 18px Inter;color:#30415F}
.sh i{width:12px;height:12px;border-radius:50%;background:#1D9E75;display:inline-block}
.sh em{font-style:normal;color:#6B7A93;font-weight:500;margin-left:auto;font-size:15px}
table{width:100%;border-collapse:collapse;font-size:16px}
th{background:#1F2A44;color:#fff;text-align:left;font-weight:600;padding:11px 12px;font-size:15px}
td{padding:11px 12px;border-bottom:1px solid #E1E7F0;white-space:nowrap}
td.n{font-family:'JetBrains Mono',monospace;font-size:15px;color:#6B7A93}
.cmds{margin-top:auto;padding:18px 22px;border-top:1px solid #E1E7F0;display:grid;gap:9px;font:500 16px 'JetBrains Mono',monospace;color:#30415F}
.cmds span{color:#6B7A93;font-family:Inter}
.foot{display:flex;gap:12px;flex-wrap:wrap}
.tag{font-size:17px;padding:7px 15px;border-radius:99px;background:#16233A;border:1px solid #243552;color:#C9D5E6}
</style></head><body>
<div class="top">
  <div>
    <div class="eyebrow">Telegram bot · Python</div>
    <h1>Lead intake bot: customer requests straight to your team</h1>
    <p class="sub">Customers answer five quick questions in Telegram. The owner instantly gets a lead card with status buttons, and every request is saved and exported to Excel.</p>
  </div>
  <div class="stats">
    <div class="stat"><b>5</b><span>form steps</span></div>
    <div class="stat"><b>3</b><span>lead statuses</span></div>
    <div class="stat"><b>3</b><span>admin commands</span></div>
    <div class="stat"><b>1 tap</b><span>Excel export</span></div>
  </div>
</div>
<div class="grid">
  <div class="col"><div class="label">Customer</div><div class="phone">
    <div class="tgh"><div class="av">LD</div><div><b>Lead Intake Demo</b><span>bot</span></div></div>
    <div class="chat">
      <div class="m">What's your name?</div>
      <div class="m me">Anna<small>19:41</small></div>
      <div class="m">Service: 🕸 Web scraping</div>
      <div class="m">Budget: $300–1,000</div>
      <div class="m me"><span class="link">anna@example.com</span><small>19:41</small></div>
      <div class="m"><b>Please check your request:</b><br><br>👤 Anna<br>🛠 🕸 Web scraping<br>💰 $300–1,000<br>📞 <span class="link">anna@example.com</span><br>📝 Daily price monitoring for 3 competitor shops</div>
      <div class="kb"><div>✅ Send request</div></div>
      <div class="kb r2" style="grid-template-columns:1fr 1fr"><div>✏️ Start over</div><div>✖️ Cancel</div></div>
    </div>
  </div></div>
  <div class="col"><div class="label">Business owner</div><div class="phone">
    <div class="tgh"><div class="av">LD</div><div><b>Lead Intake Demo</b><span>bot</span></div></div>
    <div class="chat">
      <div class="m"><b>New lead #24</b><br><br>👤 <b>Name:</b> Anna<br>🛠 <b>Service:</b> 🕸 Web scraping<br>💰 <b>Budget:</b> $300–1,000<br>📞 <b>Contact:</b> <span class="link">anna@example.com</span><br>📝 <b>Details:</b> Daily price monitoring for 3 competitor shops<br><br>🕒 2026-12-13 19:42<br><b>Status:</b> 🟡 In progress<br><i style="color:#9FB0C8">Updated by Manager</i></div>
      <div class="kb r3"><div>🟡 In progress</div><div>✅ Done</div><div>🚫 Spam</div></div>
      <div class="m me">/stats<small>19:45</small></div>
      <div class="m"><b>Leads total:</b> 25<br><b>Last 7 days:</b> 9</div>
    </div>
  </div></div>
  <div class="col"><div class="label">Export &amp; admin tools</div><div class="sheet">
    <div class="sh"><i></i>leads_2026-12-13.xlsx<em>sent by /export</em></div>
    <table><thead><tr><th>ID</th><th>Name</th><th>Service</th><th>Status</th></tr></thead><tbody>
    ROWS
    </tbody></table>
    <div class="cmds">
      <div>/leads <span>last 10 requests</span></div>
      <div>/stats <span>totals by status and service</span></div>
      <div>/export <span>all leads as an Excel file</span></div>
    </div>
  </div></div>
</div>
<div class="foot"><span class="tag">Python</span><span class="tag">python-telegram-bot</span><span class="tag">Step-by-step forms</span><span class="tag">Input validation</span><span class="tag">SQLite</span><span class="tag">Excel export</span></div>
</body></html>"""


def build_html() -> str:
    rows = "\n".join(
        f"<tr><td class='n'>{i}</td><td>{name}</td><td>{service}</td><td>{status}</td></tr>"
        for i, name, service, _, status in SHEET_ROWS
    )
    html = HTML.replace("ROWS", rows)
    if BLUR_CONTACTS:
        html = html.replace('<span class="link">', '<span class="link" style="filter:blur(5px)">')
    return html


def render_png() -> None:
    browser = next((b for b in BROWSERS if Path(b).exists()), None)
    if not browser:
        sys.exit("No Edge/Chrome found to render the PNG; open cover.html and take a screenshot.")
    profile = HERE / ".render-profile"
    subprocess.run(
        [browser, "--headless=new", "--disable-gpu", "--hide-scrollbars", f"--user-data-dir={profile}",
         "--window-size=1600,1200", "--virtual-time-budget=4000", f"--screenshot={OUT_PNG}", OUT_HTML.as_uri()],
        check=True, timeout=120,
    )
    shutil.rmtree(profile, ignore_errors=True)


if __name__ == "__main__":
    OUT_HTML.write_text(build_html(), encoding="utf-8")
    render_png()
    print(f"Saved {OUT_HTML}\nSaved {OUT_PNG}")
