# Telegram Lead Intake Bot

A Telegram bot that collects customer requests through a short step-by-step form and delivers every lead to the business owner instantly.

<p>
  <img src="screenshots/customer_form.png" alt="The customer fills in the form" width="49%">
  <img src="screenshots/owner_side.png" alt="The owner gets the lead, sets a status, checks stats and exports to Excel" width="49%">
</p>

Left: what the customer sees. Right: what the owner gets. These are screenshots of my test bot in Telegram Desktop. The customer is made up, and my own Telegram name and ID are blurred.

## What it does

**For customers**
- `/start` shows a greeting and a "Leave a request" button.
- Five quick steps: name, service (buttons), budget (buttons), contact, task details (`/skip` allowed).
- The contact step accepts a shared phone number (one tap), the customer's Telegram @username, or a typed email/phone; invalid input is rejected with a hint.
- A summary with **Send / Start over / Cancel** before anything is saved. A second request within one minute is held back with a "please wait" note, and the form stays open.

**For the business owner**
- An instant lead card in Telegram with **In progress / Done / Spam** buttons; the card updates in place.
- `/leads` shows the last 10 requests, `/stats` shows totals by status and service, `/export` sends all leads as an Excel file.
- Admin commands appear only in the admins' command menu. They answer only an admin in a private chat, so customer data never lands in a group.
- Customer text is written to Excel as plain text, so input like `=HYPERLINK(...)` can't turn into a live formula.

**Under the hood**
- `python-telegram-bot` v22 (async) with a `ConversationHandler` state machine.
- SQLite storage (`data/leads.db`), so leads survive restarts.
- Optional Google Sheets mirror (`gspread` + service account): every lead is appended to a sheet and its status is kept in sync. The bot writes only into an empty sheet; if the first tab already holds other data, it leaves the sheet untouched and keeps working without the mirror. *Not yet tested against a live sheet.*
- The bot token never appears in logs (the `httpx` request log is muted).

## Setup

```bash
python -m venv .venv
.venv\Scripts\activate            # Windows
pip install -r requirements.txt
copy .env.example .env            # then fill it in
python bot.py
```

`.env` settings:

| Key | What it is |
|---|---|
| `TELEGRAM_BOT_TOKEN` | Token from @BotFather |
| `ADMIN_IDS` | Telegram IDs that get lead cards, comma-separated (send `/myid` to the bot) |
| `BUSINESS_NAME` | Name shown in the greeting |
| `GOOGLE_SHEET_ID`, `GOOGLE_CREDENTIALS` | Optional Google Sheets mirror |

## Easy to adapt

Questions, services, budgets and texts live at the top of `bot.py`. Typical extensions: more questions or languages, file/photo uploads, CRM or email notifications, payments, appointment booking, hosting on a VPS so the bot runs 24/7.
