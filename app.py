import logging
import os
import sqlite3
from datetime import datetime, date
import calendar
import pytz

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ContextTypes,
    filters,
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# =========================
# CONFIG
# =========================
BOT_TOKEN = "8583891025:AAHKQ13YFzWjfg8rJ89dWvOfA_GgOaqM-hU"
DB_NAME = "money_tracker.db"
TZ = pytz.timezone("Asia/Manila")
WELCOME_GIF = "hello.gif"  # GIF only for /start

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# =========================
# DB
# =========================
def init_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS transactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            first_name TEXT,
            amount REAL NOT NULL,
            report_date TEXT NOT NULL
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_user_date ON transactions(user_id, report_date)")
    conn.commit()
    conn.close()

def db_insert(user_id: int, first_name: str, amount: float, d: date):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO transactions (user_id, first_name, amount, report_date) VALUES (?, ?, ?, ?)",
        (user_id, first_name or "", float(amount), d.isoformat())
    )
    conn.commit()
    conn.close()

def db_sum_month_by_day(user_id: int, year: int, month: int) -> dict:
    start = date(year, month, 1)
    last_day = calendar.monthrange(year, month)[1]
    end = date(year, month, last_day)

    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        SELECT report_date, COALESCE(SUM(amount),0)
        FROM transactions
        WHERE user_id=? AND report_date BETWEEN ? AND ?
        GROUP BY report_date
        ORDER BY report_date
    """, (user_id, start.isoformat(), end.isoformat()))
    rows = cur.fetchall()
    conn.close()
    return {r[0]: float(r[1]) for r in rows}

def db_sum_month_total(user_id: int, year: int, month: int) -> float:
    start = date(year, month, 1)
    last_day = calendar.monthrange(year, month)[1]
    end = date(year, month, last_day)

    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        SELECT COALESCE(SUM(amount),0)
        FROM transactions
        WHERE user_id=? AND report_date BETWEEN ? AND ?
    """, (user_id, start.isoformat(), end.isoformat()))
    total = cur.fetchone()[0] or 0
    conn.close()
    return float(total)

def db_count_all(user_id: int):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM transactions WHERE user_id=?", (user_id,))
    count = cur.fetchone()[0] or 0
    conn.close()
    return int(count)

def db_reset_all(user_id: int):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("DELETE FROM transactions WHERE user_id=?", (user_id,))
    conn.commit()
    conn.close()

# =========================
# HELPERS
# =========================
def today() -> date:
    return datetime.now(TZ).date()

def parse_amount(text: str):
    try:
        t = text.replace(",", "").strip()
        return float(t)
    except:
        return None

def parse_ddmmyyyy(text: str):
    try:
        return datetime.strptime(text.strip(), "%d/%m/%Y").date()
    except:
        return None

def fmt_no_symbol(x: float) -> str:
    if x == int(x):
        return f"{int(x):,}"
    return f"{x:,.2f}"

def menu_kb() -> InlineKeyboardMarkup:
    kb = [
        [InlineKeyboardButton("➕ Add Today", callback_data="add_today"),
         InlineKeyboardButton("➖ Deduct Today", callback_data="deduct_today")],
        [InlineKeyboardButton("📅 Add Date", callback_data="add_date"),
         InlineKeyboardButton("🗑 Deduct Date", callback_data="deduct_date")],
        [InlineKeyboardButton("📊 Month Total", callback_data="month_total"),
         InlineKeyboardButton("📤 Export Excel", callback_data="export_excel")],
        [InlineKeyboardButton("🧹 Reset All", callback_data="reset_all"),
         InlineKeyboardButton("ℹ️ Help", callback_data="help")]
    ]
    return InlineKeyboardMarkup(kb)

def reset_confirm_kb() -> InlineKeyboardMarkup:
    kb = [
        [InlineKeyboardButton("✅ YES, RESET ALL", callback_data="reset_confirm_yes")],
        [InlineKeyboardButton("❌ Cancel", callback_data="reset_confirm_no")]
    ]
    return InlineKeyboardMarkup(kb)

def help_text() -> str:
    return (
        "✅ Easy Use\n\n"
        "Just send number:\n"
        "• 500  (add today)\n"
        "• -200 (deduct today)\n\n"
        "Commands:\n"
        "• /add 500\n"
        "• /deduct 200\n"
        "• /adddate DD/MM/YYYY amount  (add)\n"
        "   Example: /adddate 25/03/2026 500\n"
        "• /deductdate DD/MM/YYYY amount (deduct/remove)\n"
        "   Example: /deductdate 25/03/2026 300\n"
        "• /total  (this month)\n"
        "• /export (this month Excel)\n"
        "• /reset  (RESET ALL your data)\n\n"
        "Buttons also available below 👇"
    )

# =========================
# EXCEL (like screenshot)
# =========================
def build_month_excel(user_id: int, first_name: str, year: int, month: int):
    month_name = datetime(year, month, 1).strftime("%B_%Y")
    sheet_name = f"{first_name}_{month_name}"[:31] if first_name else f"Report_{month_name}"[:31]

    by_day = db_sum_month_by_day(user_id, year, month)
    total = db_sum_month_total(user_id, year, month)

    last_day = calendar.monthrange(year, month)[1]
    start_d = date(year, month, 1)
    end_d = date(year, month, last_day)

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="2F75B5", end_color="2F75B5", fill_type="solid")
    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    thin = Side(style="thin", color="9E9E9E")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "DATE"
    ws["B1"] = "AMOUNT"
    for cell in ("A1", "B1"):
        ws[cell].font = header_font
        ws[cell].fill = header_fill
        ws[cell].alignment = center
        ws[cell].border = border

    row = 2
    for day in range(1, last_day + 1):
        d = date(year, month, day)
        key = d.isoformat()
        amount = by_day.get(key, 0.0)

        ws[f"A{row}"] = d.strftime("%d/%m/%Y")
        ws[f"B{row}"] = 0 if amount == 0 else float(amount)

        ws[f"A{row}"].alignment = center
        ws[f"B{row}"].alignment = right

        ws[f"A{row}"].border = border
        ws[f"B{row}"].border = border

        ws[f"B{row}"].number_format = '#,##0'
        row += 1

    total_row = row + 2
    ws[f"A{total_row}"] = "TOTAL="
    ws[f"B{total_row}"] = float(total)

    ws[f"A{total_row}"].font = Font(bold=True, size=12)
    ws[f"B{total_row}"].font = Font(bold=True, size=12)
    ws[f"A{total_row}"].alignment = right
    ws[f"B{total_row}"].alignment = right
    ws[f"B{total_row}"].number_format = '#,##0'

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 14

    filename = f"{first_name}_Bill_Report_{month_name}.xlsx" if first_name else f"Bill_Report_{month_name}.xlsx"
    wb.save(filename)
    return filename, start_d, end_d, total

# =========================
# START (GIF ONLY HERE)
# =========================
async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()

    caption = (
        f"👋 Hi {update.effective_user.first_name}\n\n"
        "💰 Bill Tracker Ready!\n"
        "Send number = add today\n"
        "Send -number = deduct today\n\n"
        "Example:\n500\n-200"
    )

    if update.message and os.path.exists(WELCOME_GIF):
        with open(WELCOME_GIF, "rb") as gf:
            await update.message.reply_animation(
                animation=gf,
                caption=caption,
                reply_markup=menu_kb()
            )
    else:
        await update.message.reply_text(caption, reply_markup=menu_kb())

# =========================
# COMMANDS
# =========================
async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(help_text(), reply_markup=menu_kb())

async def cmd_add(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.args:
        await update.message.reply_text("Use: /add 500", reply_markup=menu_kb())
        return
    amt = parse_amount(context.args[0])
    if amt is None or amt <= 0:
        await update.message.reply_text("❌ Invalid. Use: /add 500", reply_markup=menu_kb())
        return
    db_insert(update.effective_user.id, update.effective_user.first_name, abs(amt), today())
    await update.message.reply_text("✅ Added for today.", reply_markup=menu_kb())

async def cmd_deduct(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.args:
        await update.message.reply_text("Use: /deduct 200", reply_markup=menu_kb())
        return
    amt = parse_amount(context.args[0])
    if amt is None or amt <= 0:
        await update.message.reply_text("❌ Invalid. Use: /deduct 200", reply_markup=menu_kb())
        return
    db_insert(update.effective_user.id, update.effective_user.first_name, -abs(amt), today())
    await update.message.reply_text("✅ Deducted for today.", reply_markup=menu_kb())

async def cmd_adddate(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if len(context.args) < 2:
        await update.message.reply_text("Use: /adddate 25/03/2026 500", reply_markup=menu_kb())
        return
    d = parse_ddmmyyyy(context.args[0])
    amt = parse_amount(context.args[1])
    if not d:
        await update.message.reply_text("❌ Date must be DD/MM/YYYY", reply_markup=menu_kb())
        return
    if amt is None or amt <= 0:
        await update.message.reply_text("❌ Amount must be positive.", reply_markup=menu_kb())
        return
    db_insert(update.effective_user.id, update.effective_user.first_name, abs(amt), d)
    await update.message.reply_text(f"✅ Added for {d.strftime('%d/%m/%Y')}.", reply_markup=menu_kb())

async def cmd_deductdate(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if len(context.args) < 2:
        await update.message.reply_text("Use: /deductdate 25/03/2026 300", reply_markup=menu_kb())
        return
    d = parse_ddmmyyyy(context.args[0])
    amt = parse_amount(context.args[1])
    if not d:
        await update.message.reply_text("❌ Date must be DD/MM/YYYY", reply_markup=menu_kb())
        return
    if amt is None or amt <= 0:
        await update.message.reply_text("❌ Amount must be positive.", reply_markup=menu_kb())
        return
    db_insert(update.effective_user.id, update.effective_user.first_name, -abs(amt), d)
    await update.message.reply_text(f"✅ Deducted for {d.strftime('%d/%m/%Y')}.", reply_markup=menu_kb())

async def cmd_total(update: Update, context: ContextTypes.DEFAULT_TYPE):
    d = today()
    total = db_sum_month_total(update.effective_user.id, d.year, d.month)
    await update.message.reply_text(
        f"📊 {d.strftime('%B %Y')} TOTAL = {fmt_no_symbol(total)}",
        reply_markup=menu_kb()
    )

async def cmd_export(update: Update, context: ContextTypes.DEFAULT_TYPE):
    d = today()
    filename, start_d, end_d, total = build_month_excel(
        update.effective_user.id,
        update.effective_user.first_name or "User",
        d.year,
        d.month
    )
    try:
        with open(filename, "rb") as f:
            await update.message.reply_document(
                document=f,
                filename=filename,
                caption=(
                    f"{update.effective_user.first_name} BILL REPORT\n\n"
                    f"📅 {d.strftime('%B %Y')}\n"
                    f"📆 {start_d.strftime('%d/%m/%Y')} to {end_d.strftime('%d/%m/%Y')}\n"
                    f"💰 TOTAL: {fmt_no_symbol(total)}"
                )
            )
    finally:
        if os.path.exists(filename):
            os.remove(filename)

# RESET COMMAND (shows confirmation)
async def cmd_reset(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    count = db_count_all(user_id)
    if count == 0:
        await update.message.reply_text("No data to reset.", reply_markup=menu_kb())
        return
    await update.message.reply_text(
        f"⚠️ This will RESET ALL your data (all months).\n\nCurrent entries: {count}\n\nContinue?",
        reply_markup=reset_confirm_kb()
    )

# =========================
# BUTTONS
# =========================
async def on_button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    user_id = query.from_user.id
    first_name = query.from_user.first_name or "User"

    if query.data == "help":
        await query.message.reply_text(help_text(), reply_markup=menu_kb())
        return

    if query.data == "add_today":
        context.user_data["mode"] = "add_today"
        await query.message.reply_text("➕ Send amount for TODAY (example: 500)")
        return

    if query.data == "deduct_today":
        context.user_data["mode"] = "deduct_today"
        await query.message.reply_text("➖ Send amount to DEDUCT TODAY (example: 200)")
        return

    if query.data == "add_date":
        context.user_data["mode"] = "add_date"
        await query.message.reply_text("📅 Send: DD/MM/YYYY amount\nExample: 25/03/2026 500")
        return

    if query.data == "deduct_date":
        context.user_data["mode"] = "deduct_date"
        await query.message.reply_text("🗑 Send: DD/MM/YYYY amount\nExample: 25/03/2026 300")
        return

    if query.data == "month_total":
        d = today()
        total = db_sum_month_total(user_id, d.year, d.month)
        await query.message.reply_text(
            f"📊 {d.strftime('%B %Y')} TOTAL = {fmt_no_symbol(total)}",
            reply_markup=menu_kb()
        )
        return

    if query.data == "export_excel":
        d = today()
        filename, start_d, end_d, total = build_month_excel(
            user_id, first_name, d.year, d.month
        )
        try:
            with open(filename, "rb") as f:
                await query.message.reply_document(
                    document=f,
                    filename=filename,
                    caption=(
                        f"{first_name} BILL REPORT\n\n"
                        f"📅 {d.strftime('%B %Y')}\n"
                        f"📆 {start_d.strftime('%d/%m/%Y')} to {end_d.strftime('%d/%m/%Y')}\n"
                        f"💰 TOTAL: {fmt_no_symbol(total)}"
                    )
                )
        finally:
            if os.path.exists(filename):
                os.remove(filename)
        return

    # RESET BUTTON -> show confirmation
    if query.data == "reset_all":
        count = db_count_all(user_id)
        if count == 0:
            await query.message.reply_text("No data to reset.", reply_markup=menu_kb())
            return
        await query.message.reply_text(
            f"⚠️ This will RESET ALL your data (all months).\n\nCurrent entries: {count}\n\nContinue?",
            reply_markup=reset_confirm_kb()
        )
        return

    # RESET CONFIRM YES
    if query.data == "reset_confirm_yes":
        db_reset_all(user_id)
        context.user_data.clear()
        await query.message.reply_text("✅ Reset done. All your data deleted.", reply_markup=menu_kb())
        return

    # RESET CONFIRM NO
    if query.data == "reset_confirm_no":
        context.user_data.clear()
        await query.message.reply_text("❌ Reset cancelled.", reply_markup=menu_kb())
        return

# =========================
# TEXT INPUT (modes + default just-number)
# =========================
async def on_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    txt = (update.message.text or "").strip()
    user_id = update.effective_user.id
    first_name = update.effective_user.first_name or "User"
    mode = context.user_data.get("mode")

    # No mode -> allow just number for today (supports negative)
    if not mode:
        amt = parse_amount(txt)
        if amt is None:
            return
        db_insert(user_id, first_name, float(amt), today())
        context.user_data.clear()
        await update.message.reply_text("✅ Saved for today.", reply_markup=menu_kb())
        return

    # Mode add/deduct today
    if mode in ("add_today", "deduct_today"):
        amt = parse_amount(txt)
        if amt is None or amt <= 0:
            await update.message.reply_text("❌ Send a valid number (example: 500)")
            return
        signed = abs(amt) if mode == "add_today" else -abs(amt)
        db_insert(user_id, first_name, signed, today())
        context.user_data.clear()
        await update.message.reply_text("✅ Saved.", reply_markup=menu_kb())
        return

    # Mode add/deduct specific date: "DD/MM/YYYY amount"
    if mode in ("add_date", "deduct_date"):
        parts = txt.split()
        if len(parts) != 2:
            await update.message.reply_text("❌ Format: DD/MM/YYYY amount\nExample: 25/03/2026 500")
            return
        d = parse_ddmmyyyy(parts[0])
        amt = parse_amount(parts[1])
        if not d:
            await update.message.reply_text("❌ Date must be DD/MM/YYYY")
            return
        if amt is None or amt <= 0:
            await update.message.reply_text("❌ Amount must be positive number")
            return
        signed = abs(amt) if mode == "add_date" else -abs(amt)
        db_insert(user_id, first_name, signed, d)
        context.user_data.clear()
        await update.message.reply_text(f"✅ Saved for {d.strftime('%d/%m/%Y')}.", reply_markup=menu_kb())
        return

# =========================
# MAIN
# =========================
def main():
    init_db()

    app = Application.builder().token(BOT_TOKEN).build()

    # Commands
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("add", cmd_add))
    app.add_handler(CommandHandler("deduct", cmd_deduct))
    app.add_handler(CommandHandler("adddate", cmd_adddate))
    app.add_handler(CommandHandler("deductdate", cmd_deductdate))
    app.add_handler(CommandHandler("total", cmd_total))
    app.add_handler(CommandHandler("export", cmd_export))
    app.add_handler(CommandHandler("reset", cmd_reset))

    # Buttons + Text
    app.add_handler(CallbackQueryHandler(on_button))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_text))

    print("🤖 Bot running...")
    app.run_polling(allowed_updates=Update.ALL_TYPES)

if __name__ == "__main__":
    main()