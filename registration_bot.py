"""
=============================================================
  Telegram Registration Bot
  - Collects Name + Email via conversation
  - Shows a confirmation screen with ✅ Confirm / ❌ Cancel
  - Saves confirmed entries to registrations.xlsx
  - Adds a Timestamp column automatically
  - Prevents duplicate submissions (by Telegram user ID)
=============================================================

SETUP INSTRUCTIONS
------------------
1. Install dependencies:
       pip install python-telegram-bot openpyxl

2. Create a bot with @BotFather on Telegram and copy the token.

3. Replace BOT_TOKEN below with your actual token.

4. Run:
       python registration_bot.py

The Excel file (registrations.xlsx) will be created automatically
in the same folder as this script.
"""

import logging
import os
from datetime import datetime

# python-telegram-bot imports
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ContextTypes,
    ConversationHandler,
    filters,
)

# openpyxl for Excel handling
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# ── CONFIGURATION ─────────────────────────────────────────────────────────────
import os
BOT_TOKEN = os.getenv("BOT_TOKEN")  # ← paste your token from @BotFather
EXCEL_FILE = "/data/registrations.xlsx"    # Excel file saved next to this script

# ── CONVERSATION STATES ───────────────────────────────────────────────────────
# These integers represent each step of the conversation
ASK_NAME, ASK_EMAIL, CONFIRM = range(3)

# ── LOGGING ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)


# ═══════════════════════════════════════════════════════════════════════════════
#  EXCEL HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

def init_excel():
    """
    Create the Excel file with a styled header row if it doesn't exist yet.
    Columns: Name | Email | Timestamp | Telegram ID
    """
    if os.path.exists(EXCEL_FILE):
        return  # already exists — nothing to do

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Registrations"

    # Header labels
    headers = ["Name", "Email", "Timestamp", "Telegram ID"]
    ws.append(headers)

    # Style the header row: bold white text on a dark blue background
    header_fill = PatternFill("solid", fgColor="2F4F7F")
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    for cell in ws[1]:
        cell.fill      = header_fill
        cell.font      = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Set column widths so everything is readable
    ws.column_dimensions["A"].width = 28  # Name
    ws.column_dimensions["B"].width = 35  # Email
    ws.column_dimensions["C"].width = 22  # Timestamp
    ws.column_dimensions["D"].width = 18  # Telegram ID

    ws.row_dimensions[1].height = 20

    wb.save(EXCEL_FILE)
    logger.info("Created new Excel file: %s", EXCEL_FILE)


def is_duplicate(telegram_id: int) -> bool:
    """
    Return True if this Telegram user ID already has an entry in the Excel file.
    This prevents the same user from submitting twice.
    """
    if not os.path.exists(EXCEL_FILE):
        return False

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    # Column D (index 4) holds the Telegram ID; skip row 1 (header)
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[3] == telegram_id:   # row[3] = column D
            return True

    return False


def save_to_excel(name: str, email: str, telegram_id: int):
    """
    Append one new row to the Excel file with the provided data.
    Creates the file first if it doesn't exist.
    """
    init_excel()  # safe to call every time — only creates if missing

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws.append([name, email, timestamp, telegram_id])

    # Apply light alternating row color for readability
    row_num  = ws.max_row
    row_fill = PatternFill("solid", fgColor="EAF2FB") if row_num % 2 == 0 else None
    if row_fill:
        for cell in ws[row_num]:
            cell.fill = row_fill
            cell.font = Font(name="Arial", size=10)
    else:
        for cell in ws[row_num]:
            cell.font = Font(name="Arial", size=10)

    wb.save(EXCEL_FILE)
    logger.info("Saved entry — Name: %s | Email: %s | ID: %s", name, email, telegram_id)


# ═══════════════════════════════════════════════════════════════════════════════
#  CONVERSATION HANDLERS
# ═══════════════════════════════════════════════════════════════════════════════

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    /start command — entry point of the conversation.
    Checks for duplicate first, then asks for the user's name.
    """
    user_id = update.effective_user.id

    # ── Duplicate check ───────────────────────────────────────────────────────
    if is_duplicate(user_id):
        await update.message.reply_text(
            "⚠️ You have already submitted your information.\n"
            "Each user can only register once."
        )
        return ConversationHandler.END  # stop the conversation here

    # ── Start the flow ────────────────────────────────────────────────────────
    await update.message.reply_text(
        "👋 Welcome to the Registration Bot!\n\n"
        "Please enter your <b>full name</b>:",
        parse_mode="HTML",
    )
    return ASK_NAME   # move to the next state


async def ask_name(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Receives the user's name, stores it, then asks for the email.
    """
    name = update.message.text.strip()

    if len(name) < 2:
        await update.message.reply_text("⚠️ Name is too short. Please enter your full name:")
        return ASK_NAME  # stay on the same step

    # Store name in context.user_data (temporary, per-user dictionary)
    context.user_data["name"] = name

    await update.message.reply_text(
        f"Got it, <b>{name}</b>! 👍\n\n"
        "Now please enter your <b>email address</b>:",
        parse_mode="HTML",
    )
    return ASK_EMAIL   # move to next state


async def ask_email(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Receives the email address, does basic validation,
    then shows the confirmation card with ✅ / ❌ buttons.
    """
    import re
    email = update.message.text.strip()

    # Simple email format check
    if not re.match(r"^[\w\.\+\-]+@[\w\-]+\.[a-zA-Z]{2,}$", email):
        await update.message.reply_text(
            "⚠️ That doesn't look like a valid email.\n"
            "Please enter a valid address (e.g. <code>you@example.com</code>):",
            parse_mode="HTML",
        )
        return ASK_EMAIL  # stay on the same step

    context.user_data["email"] = email

    # Pull saved name to build the summary
    name = context.user_data["name"]

    # Build the confirmation keyboard
    keyboard = InlineKeyboardMarkup([
        [
            InlineKeyboardButton("✅ Confirm", callback_data="confirm"),
            InlineKeyboardButton("❌ Cancel",  callback_data="cancel"),
        ]
    ])

    await update.message.reply_text(
        "📋 <b>Please confirm your information:</b>\n\n"
        f"👤 <b>Name:</b>  {name}\n"
        f"📧 <b>Email:</b> {email}",
        parse_mode="HTML",
        reply_markup=keyboard,
    )
    return CONFIRM   # wait for button press


async def handle_confirm(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Called when the user presses ✅ Confirm.
    Saves the data to Excel and ends the conversation.
    """
    query = update.callback_query
    await query.answer()   # removes the "loading" spinner on the button

    name      = context.user_data["name"]
    email     = context.user_data["email"]
    user_id   = update.effective_user.id

    # ── Final duplicate check (edge case: user clicked confirm twice) ─────────
    if is_duplicate(user_id):
        await query.edit_message_text("⚠️ Your information was already saved. No duplicates allowed.")
        return ConversationHandler.END

    # ── Save to Excel ─────────────────────────────────────────────────────────
    save_to_excel(name, email, user_id)

    await query.edit_message_text(
        "✅ <b>Your information has been submitted successfully!</b>\n\n"
        f"👤 <b>Name:</b>  {name}\n"
        f"📧 <b>Email:</b> {email}\n\n"
        "Thank you for registering! 🎉",
        parse_mode="HTML",
    )

    context.user_data.clear()   # clean up temporary data
    return ConversationHandler.END


async def handle_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Called when the user presses ❌ Cancel.
    Clears stored data and ends the conversation.
    """
    query = update.callback_query
    await query.answer()

    await query.edit_message_text(
        "❌ Registration cancelled.\n\n"
        "Send /start whenever you'd like to try again."
    )

    context.user_data.clear()
    return ConversationHandler.END


async def cancel_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Handles the /cancel text command — exits the conversation at any step.
    """
    await update.message.reply_text(
        "❌ Registration cancelled.\n\n"
        "Send /start whenever you'd like to try again."
    )
    context.user_data.clear()
    return ConversationHandler.END


# ═══════════════════════════════════════════════════════════════════════════════
#  MAIN — wire everything together and start polling
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    # Make sure the Excel file exists before the first user arrives
    init_excel()

    # Build the application with your bot token
    app = ApplicationBuilder().token(BOT_TOKEN).build()

    # ── ConversationHandler wires the multi-step flow together ────────────────
    conv_handler = ConversationHandler(
        # The conversation starts when the user sends /start
        entry_points=[CommandHandler("start", start)],

        # Each state maps to a handler that processes the user's input
        states={
            ASK_NAME:  [MessageHandler(filters.TEXT & ~filters.COMMAND, ask_name)],
            ASK_EMAIL: [MessageHandler(filters.TEXT & ~filters.COMMAND, ask_email)],
            CONFIRM:   [
                CallbackQueryHandler(handle_confirm, pattern="^confirm$"),
                CallbackQueryHandler(handle_cancel,  pattern="^cancel$"),
            ],
        },

        # /cancel always works, no matter which step the user is on
        fallbacks=[CommandHandler("cancel", cancel_command)],
    )

    app.add_handler(conv_handler)

    logger.info("Bot is running — press Ctrl+C to stop.")
    app.run_polling()   # starts the bot and waits for messages


if __name__ == "__main__":
    main()
