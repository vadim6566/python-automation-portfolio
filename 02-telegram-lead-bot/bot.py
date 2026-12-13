"""Lead intake Telegram bot.

Customers fill in a short step-by-step form (name, service, budget, contact, details).
Each request is saved to SQLite (optionally mirrored to Google Sheets), and the business owner
instantly gets a lead card in Telegram with status buttons. Admin commands: /leads, /stats, /export.

Run:  python bot.py   (settings come from .env, see .env.example)
"""
from __future__ import annotations

import asyncio
import html
import logging
import os
import re
import sys
from datetime import datetime, timedelta
from pathlib import Path
from warnings import filterwarnings

from dotenv import load_dotenv
from telegram import (
    BotCommand, BotCommandScopeChat, InlineKeyboardButton, InlineKeyboardMarkup,
    KeyboardButton, ReplyKeyboardMarkup, ReplyKeyboardRemove, Update,
)
from telegram.constants import ParseMode
from telegram.error import BadRequest, TelegramError
from telegram.ext import (
    Application, CallbackQueryHandler, CommandHandler, ContextTypes,
    ConversationHandler, MessageHandler, filters,
)
from telegram.warnings import PTBUserWarning

from storage import STATUSES, Lead, LeadStore, SheetsMirror

HERE = Path(__file__).parent
load_dotenv(HERE / ".env")

TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
ADMIN_IDS = {int(x) for x in re.findall(r"-?\d+", os.getenv("ADMIN_IDS", ""))}
BUSINESS_NAME = os.getenv("BUSINESS_NAME", "Demo Automation Studio")
SHEET_ID = os.getenv("GOOGLE_SHEET_ID", "").strip()
CREDENTIALS = os.getenv("GOOGLE_CREDENTIALS", "").strip()
RESUBMIT_COOLDOWN = timedelta(minutes=1)

SERVICES = {
    "scraping": "🕸 Web scraping",
    "bot": "🤖 Telegram bot",
    "sheets": "📊 Google Sheets automation",
    "ai": "✨ AI integration",
    "other": "💬 Something else",
}
BUDGETS = {
    "lt100": "Under $100",
    "100_300": "$100–300",
    "300_1000": "$300–1,000",
    "gt1000": "Over $1,000",
    "unknown": "Not sure yet",
}

NAME, SERVICE, BUDGET, CONTACT, DETAILS, CONFIRM = range(6)

EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")
PHONE_RE = re.compile(r"^\+?[\d\s()-]{7,20}$")
USERNAME_RE = re.compile(r"^@[A-Za-z][A-Za-z0-9_]{4,31}$")


def is_phone(text: str) -> bool:
    """Phone-like characters only, and 7 to 15 actual digits (separators alone are not a number)."""
    return bool(PHONE_RE.match(text)) and 7 <= sum(ch.isdigit() for ch in text) <= 15

log = logging.getLogger("leadbot")
store = LeadStore(HERE / "data" / "leads.db")
sheets: SheetsMirror | None = None


# ---------------------------------------------------------------- helpers

def esc(text: str) -> str:
    return html.escape(text or "")


def is_admin(update: Update) -> bool:
    return bool(update.effective_user and update.effective_user.id in ADMIN_IDS)


def is_admin_private(update: Update) -> bool:
    """Admin commands reveal customer data, so they only answer in a private chat with an admin."""
    return is_admin(update) and bool(update.effective_chat and update.effective_chat.type == "private")


def keyboard(options: dict[str, str], prefix: str, per_row: int = 1) -> InlineKeyboardMarkup:
    buttons = [InlineKeyboardButton(label, callback_data=f"{prefix}:{key}") for key, label in options.items()]
    return InlineKeyboardMarkup([buttons[i:i + per_row] for i in range(0, len(buttons), per_row)])


def lead_card(lead: Lead) -> str:
    tg = f"@{esc(lead.username)}" if lead.username else "no username"
    return (
        f"<b>New lead #{lead.id}</b>\n\n"
        f"👤 <b>Name:</b> {esc(lead.name)}\n"
        f"🛠 <b>Service:</b> {esc(lead.service)}\n"
        f"💰 <b>Budget:</b> {esc(lead.budget)}\n"
        f"📞 <b>Contact:</b> {esc(lead.contact)}\n"
        f"📝 <b>Details:</b> {esc(lead.details) or '—'}\n\n"
        f"🔗 Telegram: {tg} (<code>{lead.user_id}</code>)\n"
        f"🕒 {lead.created_at}\n"
        f"<b>Status:</b> {STATUSES[lead.status]}"
    )


def status_buttons(lead_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([[
        InlineKeyboardButton("🟡 In progress", callback_data=f"st:{lead_id}:in_progress"),
        InlineKeyboardButton("✅ Done", callback_data=f"st:{lead_id}:done"),
        InlineKeyboardButton("🚫 Spam", callback_data=f"st:{lead_id}:spam"),
    ]])


def summary(data: dict) -> str:
    return (
        "<b>Please check your request:</b>\n\n"
        f"👤 {esc(data['name'])}\n"
        f"🛠 {esc(data['service'])}\n"
        f"💰 {esc(data['budget'])}\n"
        f"📞 {esc(data['contact'])}\n"
        f"📝 {esc(data['details']) or '—'}"
    )


async def mirror(action: str, lead: Lead) -> None:
    """Send the change to Google Sheets without blocking the bot; a failure never loses the lead."""
    if not sheets:
        return
    try:
        func = sheets.append if action == "append" else sheets.update_status
        await asyncio.to_thread(func, lead)
    except Exception:
        log.exception("Google Sheets sync failed for lead #%s", lead.id)


# ---------------------------------------------------------------- customer flow

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.clear()
    await update.effective_message.reply_text(
        f"👋 Hi! This is <b>{esc(BUSINESS_NAME)}</b>.\n\n"
        "Leave a request in under a minute: tell us what you need, "
        "and we'll get back to you with a plan and a price.",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("📝 Leave a request", callback_data="lead:start")]]),
    )
    return ConversationHandler.END


async def begin(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if update.callback_query:
        await update.callback_query.answer()
    context.user_data.clear()
    await update.effective_message.reply_text("What's your name?", reply_markup=ReplyKeyboardRemove())
    return NAME


async def got_name(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    name = update.message.text.strip()
    if not 2 <= len(name) <= 60:
        await update.message.reply_text("Please send a name between 2 and 60 characters.")
        return NAME
    context.user_data["name"] = name
    await update.message.reply_text(
        f"Nice to meet you, {name}! What do you need help with?",
        reply_markup=keyboard(SERVICES, "svc"),
    )
    return SERVICE


async def got_service(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()
    context.user_data["service"] = SERVICES[query.data.split(":", 1)[1]]
    await query.edit_message_text(f"Service: {context.user_data['service']}")
    await query.message.reply_text("What budget do you have in mind?", reply_markup=keyboard(BUDGETS, "bud", 2))
    return BUDGET


async def got_budget(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()
    context.user_data["budget"] = BUDGETS[query.data.split(":", 1)[1]]
    await query.edit_message_text(f"Budget: {context.user_data['budget']}")

    buttons = [[KeyboardButton("📱 Share my phone number", request_contact=True)]]
    username = update.effective_user.username
    if username:
        buttons.append([KeyboardButton(f"Use @{username}")])
    await query.message.reply_text(
        "How can we reach you? Tap a button below or type your email.",
        reply_markup=ReplyKeyboardMarkup(buttons, resize_keyboard=True, one_time_keyboard=True),
    )
    return CONTACT


async def got_contact(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    msg = update.message
    if msg.contact:
        contact = msg.contact.phone_number
        contact = contact if contact.startswith("+") else f"+{contact}"
    else:
        text = msg.text.strip()
        if text.startswith("Use @"):
            text = text[4:]
        if not (EMAIL_RE.match(text) or is_phone(text) or USERNAME_RE.match(text)):
            await msg.reply_text("That doesn't look like an email, phone number or @username. Please try again.")
            return CONTACT
        contact = text
    context.user_data["contact"] = contact
    await msg.reply_text(
        "Last step: describe the task in a few sentences.\nNothing to add? Send /skip.",
        reply_markup=ReplyKeyboardRemove(),
    )
    return DETAILS


async def got_details(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    details = "" if update.message.text.startswith("/skip") else update.message.text.strip()[:1500]
    context.user_data["details"] = details
    await update.message.reply_text(
        summary(context.user_data),
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("✅ Send request", callback_data="confirm:send")],
            [InlineKeyboardButton("✏️ Start over", callback_data="confirm:restart"),
             InlineKeyboardButton("✖️ Cancel", callback_data="confirm:cancel")],
        ]),
    )
    return CONFIRM


async def confirm(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    action = query.data.split(":", 1)[1]

    if action == "restart":
        await query.edit_message_reply_markup(None)
        return await begin(update, context)  # begin() answers the callback itself
    if action == "cancel":
        await query.answer()
        await query.edit_message_text("Request cancelled. Send /start whenever you're ready.")
        context.user_data.clear()
        return ConversationHandler.END

    user = update.effective_user
    last = store.last_lead_time(user.id)
    if last and datetime.now() - last < RESUBMIT_COOLDOWN:
        # The form stays open, so the customer can press "Send" again in a minute.
        await query.answer("You've just sent a request. Please wait a minute before sending another one.",
                           show_alert=True)
        return CONFIRM
    await query.answer()

    data = context.user_data
    lead = store.add(user.id, user.username or "", data["name"], data["service"], data["budget"],
                     data["contact"], data.get("details", ""))
    log.info("Lead #%s saved (%s, %s)", lead.id, lead.service, lead.budget)
    try:  # a failed confirmation to the customer must not stop the owner alerts below
        await query.edit_message_text(
            summary(data) + f"\n\n<b>✅ Sent! Request #{lead.id}.</b> We'll reply within one business day.",
            parse_mode=ParseMode.HTML,
        )
    except TelegramError as exc:
        log.warning("Could not confirm lead #%s to the customer: %s", lead.id, exc)
    context.user_data.clear()

    for admin_id in ADMIN_IDS:
        try:
            await context.bot.send_message(admin_id, lead_card(lead), parse_mode=ParseMode.HTML,
                                           reply_markup=status_buttons(lead.id))
        except TelegramError as exc:
            log.warning("Could not notify admin %s: %s", admin_id, exc)
    await mirror("append", lead)
    return ConversationHandler.END


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.clear()
    await update.effective_message.reply_text(
        "Okay, cancelled. Send /start to begin again.", reply_markup=ReplyKeyboardRemove()
    )
    return ConversationHandler.END


async def use_buttons(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text("Please choose one of the options above 👆")


# ---------------------------------------------------------------- admin

async def set_status(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    if not is_admin(update):
        await query.answer("Admins only", show_alert=True)
        return
    _, lead_id, status = query.data.split(":")
    lead = store.set_status(int(lead_id), status)
    if lead is None:
        await query.answer("Lead not found", show_alert=True)
        return
    await query.answer(f"Lead #{lead.id}: {STATUSES[status]}")
    try:
        await query.edit_message_text(
            lead_card(lead) + f"\n<i>Updated by {esc(update.effective_user.first_name)}</i>",
            parse_mode=ParseMode.HTML, reply_markup=status_buttons(lead.id),
        )
    except BadRequest as exc:  # same status clicked twice: the card is already up to date
        if "not modified" not in str(exc):
            raise
    await mirror("status", lead)


async def leads_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not is_admin_private(update):
        return
    leads = store.recent(10)
    if not leads:
        await update.message.reply_text("No leads yet.")
        return
    lines = [
        f"#{l.id} · {l.created_at} · {STATUSES[l.status]}\n   {esc(l.name)} — {esc(l.service)}, {esc(l.budget)}"
        for l in leads
    ]
    await update.message.reply_text("<b>Last leads</b>\n\n" + "\n".join(lines), parse_mode=ParseMode.HTML)


async def stats_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not is_admin_private(update):
        return
    s = store.stats()
    statuses = "\n".join(f"   {label}: {s['by_status'].get(key, 0)}" for key, label in STATUSES.items())
    services = "\n".join(f"   {esc(name)}: {n}" for name, n in s["by_service"]) or "   —"
    await update.message.reply_text(
        f"<b>Leads total:</b> {s['total']}\n<b>Last 7 days:</b> {s['week']}\n\n"
        f"<b>By status</b>\n{statuses}\n\n<b>By service</b>\n{services}",
        parse_mode=ParseMode.HTML,
    )


async def export_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not is_admin_private(update):
        return
    path = store.export_xlsx(HERE / "data" / f"leads_{datetime.now():%Y-%m-%d}.xlsx")
    with path.open("rb") as f:
        await update.message.reply_document(f, filename=path.name, caption="All leads in Excel")


async def myid_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        f"Your Telegram ID: <code>{update.effective_user.id}</code>\n"
        "Put it into ADMIN_IDS in .env to receive lead notifications.",
        parse_mode=ParseMode.HTML,
    )


async def stale_button(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.callback_query.answer("This button is no longer active. Send /start to begin.", show_alert=True)


async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    log.error("Unhandled error", exc_info=context.error)


# ---------------------------------------------------------------- setup

async def post_init(app: Application) -> None:
    global sheets
    customer_cmds = [BotCommand("start", "Main menu"), BotCommand("new", "Leave a request"),
                     BotCommand("cancel", "Cancel the current request")]
    admin_cmds = customer_cmds + [BotCommand("leads", "Last 10 leads"), BotCommand("stats", "Lead statistics"),
                                  BotCommand("export", "All leads in Excel")]
    await app.bot.set_my_commands(customer_cmds)
    for admin_id in ADMIN_IDS:
        try:
            await app.bot.set_my_commands(admin_cmds, scope=BotCommandScopeChat(admin_id))
        except TelegramError as exc:
            log.warning("Could not set admin commands for %s: %s", admin_id, exc)
    await app.bot.set_my_short_description(f"{BUSINESS_NAME}: leave a request in under a minute.")
    await app.bot.set_my_description(
        "Tell us what you need: web scraping, Telegram bots, Google Sheets automation or AI integration. "
        "Tap Start and answer five quick questions."
    )
    if SHEET_ID and CREDENTIALS:
        try:
            sheets = await asyncio.to_thread(SheetsMirror, SHEET_ID, CREDENTIALS)
        except Exception:
            log.exception("Google Sheets is configured but not reachable; leads are still saved locally")
    me = await app.bot.get_me()
    log.info("Bot @%s is running. Admins: %s. Google Sheets: %s",
             me.username, len(ADMIN_IDS), "on" if sheets else "off")


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(name)s: %(message)s",
                        datefmt="%H:%M:%S")
    logging.getLogger("httpx").setLevel(logging.WARNING)  # its request log contains the bot token
    filterwarnings("ignore", message=r".*CallbackQueryHandler", category=PTBUserWarning)

    if not TOKEN or ":" not in TOKEN:
        sys.exit("TELEGRAM_BOT_TOKEN is missing in .env (copy .env.example to .env and paste the token).")
    if not ADMIN_IDS:
        log.warning("ADMIN_IDS is empty: leads are saved, but nobody gets notifications. Send /myid to the bot.")

    app = Application.builder().token(TOKEN).post_init(post_init).build()

    text = filters.TEXT & ~filters.COMMAND
    app.add_handler(ConversationHandler(
        entry_points=[CallbackQueryHandler(begin, pattern=r"^lead:start$"), CommandHandler("new", begin)],
        states={
            NAME: [MessageHandler(text, got_name)],
            SERVICE: [CallbackQueryHandler(got_service, pattern=r"^svc:"), MessageHandler(text, use_buttons)],
            BUDGET: [CallbackQueryHandler(got_budget, pattern=r"^bud:"), MessageHandler(text, use_buttons)],
            CONTACT: [MessageHandler(filters.CONTACT | text, got_contact)],
            DETAILS: [MessageHandler(text, got_details), CommandHandler("skip", got_details)],
            CONFIRM: [CallbackQueryHandler(confirm, pattern=r"^confirm:"), MessageHandler(text, use_buttons)],
        },
        fallbacks=[CommandHandler("cancel", cancel), CommandHandler("start", start),
                   CallbackQueryHandler(begin, pattern=r"^lead:start$")],
        allow_reentry=True,
    ))
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("cancel", cancel))
    app.add_handler(CommandHandler("myid", myid_cmd))
    app.add_handler(CommandHandler("leads", leads_cmd))
    app.add_handler(CommandHandler("stats", stats_cmd))
    app.add_handler(CommandHandler("export", export_cmd))
    app.add_handler(CallbackQueryHandler(set_status, pattern=r"^st:\d+:\w+$"))
    app.add_handler(CallbackQueryHandler(stale_button))
    app.add_error_handler(on_error)

    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
