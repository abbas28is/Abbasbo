import os
import threading
from http.server import HTTPServer, BaseHTTPRequestHandler
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    ApplicationBuilder, CommandHandler, MessageHandler, 
    CallbackQueryHandler, ContextTypes, ConversationHandler, filters
)
from telegram.request import HTTPXRequest

# ================= =================
# 1. خادم وهمي لمنع Render من إيقاف الخدمة
# ================= =================
class DummyHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b"Bot is running successfully!")

def run_dummy_server():
    port = int(os.environ.get("PORT", 10000))
    server = HTTPServer(('0.0.0.0', port), DummyHandler)
    server.serve_forever()

threading.Thread(target=run_dummy_server, daemon=True).start()

# ================= =================
# 2. إعدادات الثوابت
# ================= =================
EXCEL_FILE = "Dhiaa_QiCard_Report.xlsx"
BOT_TOKEN = "8801527940:AAF5HnRTtXv8KkFY-Gy57JfAsUjlTexFjZc"

# حالات المحادثة
AMOUNT, FEE, PAID, REMAINING, DATE_CHOICE, CUSTOM_DATE, NOTE_CHOICE, CUSTOM_NOTE = range(8)

def create_or_load_workbook():
    if os.path.exists(EXCEL_FILE):
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        return wb, ws

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "الحركات"
    ws.views.sheetView[0].rightToLeft = True

    black_fill = PatternFill(start_color="000000", end_color="000000", fill_type="solid")
    header_gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    
    white_font_title = Font(name="Arial", size=18, bold=True, color="FFFF00")
    white_font_sub = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    header_font = Font(name="Arial", size=11, bold=True, color="000000")

    thin_border = Border(
        left=Side(style='thin', color='000000'), right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'), bottom=Side(style='thin', color='000000')
    )
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.merge_cells("B1:G1")
    ws["B1"] = "مـنـفـذ ضــيــاء كـي كـارد"
    ws["B1"].fill = black_fill
    ws["B1"].font = white_font_title
    ws["B1"].alignment = align_center

    ws.merge_cells("B2:G2")
    ws["B2"] = "العنوان : الجزيرة اليوبة      |      0776 274 4828"
    ws["B2"].fill = black_fill
    ws["B2"].font = white_font_sub
    ws["B2"].alignment = align_center

    headers = ["ت", "مبلغ الشحن", "أجور الشحن", "الواصل", "الباقي", "التاريخ", "الملاحظات"]
    cols = ["A", "B", "C", "D", "E", "F", "G"]

    for col, header in zip(cols, headers):
        cell = ws[f"{col}4"]
        cell.value = header
        cell.fill = header_gray_fill
        cell.font = header_font
        cell.alignment = align_center
        cell.border = thin_border

    column_widths = {'A': 6, 'B': 22, 'C': 18, 'D': 18, 'E': 18, 'F': 15, 'G': 25}
    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width

    wb.save(EXCEL_FILE)
    return wb, ws

def add_entry(amount, fee, paid, remaining, date_str, note):
    wb, ws = create_or_load_workbook()
    
    # التعديل المهم: استخدام الصف 5 فقط دائماً لتكون خانة واحدة مستبدلة
    row = 5
    seq = 1

    ws[f"A{row}"] = seq
    ws[f"B{row}"] = amount
    ws[f"C{row}"] = fee
    ws[f"D{row}"] = paid
    ws[f"E{row}"] = remaining
    ws[f"F{row}"] = date_str
    ws[f"G{row}"] = note

    align_center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin', color='000000'), right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'), bottom=Side(style='thin', color='000000')
    )

    yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    for col in ["A", "B", "C", "D", "E", "F", "G"]:
        cell = ws[f"{col}{row}"]
        cell.alignment = align_center
        cell.border = thin_border
        
    ws[f"A{row}"].fill = green_fill
    ws[f"B{row}"].fill = yellow_fill
    ws[f"C{row}"].fill = green_fill
    ws[f"D{row}"].fill = green_fill
    ws[f"E{row}"].fill = green_fill
    
    ws[f"B{row}"].number_format = '"IQD " #,##0;[Red]"IQD " -#,##0'
    ws[f"C{row}"].number_format = '"IQD " #,##0.000;[Red]"IQD " -#,##0.000'
    ws[f"D{row}"].number_format = '"IQD " #,##0.000;[Red]"IQD " -#,##0.000'
    ws[f"E{row}"].number_format = '#,##0;[Red]-#,##0'
    
    ws[f"E{row}"].font = Font(name="Arial", size=10, bold=True, color="C00000")
    ws[f"F{row}"].font = Font(name="Arial", size=10, bold=True, color="006100")
    ws[f"G{row}"].font = Font(name="Arial", size=10, bold=False, color="000000")

    wb.save(EXCEL_FILE)
    return seq

# ================= =================
# 3. دوائر المحادثة التفاعلية
# ================= =================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = "👋 أهلاً بك! لإضافة حركة جديدة للجدول، اضغط على الزر أدناه:"
    keyboard = [[InlineKeyboardButton("➕ إضافة حركة جديدة", callback_data="new_entry")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    if update.message:
        await update.message.reply_text(msg, reply_markup=reply_markup)
    else:
        await update.callback_query.message.reply_text(msg, reply_markup=reply_markup)
    return ConversationHandler.END

async def ask_amount(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    await query.message.reply_text("💰 أرسل الآن **مبلغ الشحن** (يمكنك استخدام الأرقام الموجبة أو السالبة):")
    return AMOUNT

async def get_amount(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        context.user_data['amount'] = float(update.message.text.strip())
        await update.message.reply_text("🛠 أرسل الآن **أجور الشحن**:")
        return FEE
    except ValueError:
        await update.message.reply_text("❌ يرجى إدخال رقم صحيح لمبلغ الشحن:")
        return AMOUNT

async def get_fee(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        context.user_data['fee'] = float(update.message.text.strip())
        await update.message.reply_text("💵 أرسل الآن مبلغ **الواصل**:")
        return PAID
    except ValueError:
        await update.message.reply_text("❌ يرجى إدخال رقم صحيح لأجور الشحن:")
        return FEE

async def get_paid(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        context.user_data['paid'] = float(update.message.text.strip())
        await update.message.reply_text("🔻 أرسل الآن مبلغ **الباقي** (إدخال يدوي):")
        return REMAINING
    except ValueError:
        await update.message.reply_text("❌ يرجى إدخال رقم صحيح لمبلغ الواصل:")
        return PAID

async def get_remaining(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        context.user_data['remaining'] = float(update.message.text.strip())
        
        keyboard = [
            [InlineKeyboardButton("📅 تاريخ اليوم تلقائياً", callback_data="date_today")],
            [InlineKeyboardButton("✏️ إدخال تاريخ مخصص", callback_data="date_custom")]
        ]
        await update.message.reply_text("📅 هل تريد استخدام تاريخ اليوم أم إدخال تاريخ مخصص؟", reply_markup=InlineKeyboardMarkup(keyboard))
        return DATE_CHOICE
    except ValueError:
        await update.message.reply_text("❌ يرجى إدخال رقم صحيح لمبلغ الباقي:")
        return REMAINING

async def date_choice_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    if query.data == "date_today":
        context.user_data['date'] = datetime.now().strftime("%d/%m/%Y")
        return await ask_note_choice(query.message, context)
    else:
        await query.message.reply_text("✏️ أرسل التاريخ بالصيغة الصحيحة (مثال: `22/07/2026`):", parse_mode="Markdown")
        return CUSTOM_DATE

async def get_custom_date(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['date'] = update.message.text.strip()
    return await ask_note_choice(update.message, context)

async def ask_note_choice(message, context):
    keyboard = [
        [InlineKeyboardButton("✅ نعم، أضف ملاحظة", callback_data="note_yes")],
        [InlineKeyboardButton("❌ لا، بدون ملاحظة", callback_data="note_no")]
    ]
    await message.reply_text("📝 هل تريد إضافة ملاحظة لهذه الحركة؟", reply_markup=InlineKeyboardMarkup(keyboard))
    return NOTE_CHOICE

async def note_choice_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    if query.data == "note_yes":
        await query.message.reply_text("✍️ اكتب الملاحظة التي تريد إضافتها:")
        return CUSTOM_NOTE
    else:
        context.user_data['note'] = ""
        return await finalize_entry(query.message, context)

async def get_custom_note(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['note'] = update.message.text.strip()
    return await finalize_entry(update.message, context)

async def finalize_entry(message, context):
    d = context.user_data
    seq = add_entry(d['amount'], d['fee'], d['paid'], d['remaining'], d['date'], d['note'])

    response = (
        f"✅ **تم تحديث كشف الحركة الجديدة بنجاح!**\n\n"
        f"🔢 **التسلسل:** {seq}\n"
        f"💰 **مبلغ الشحن:** {d['amount']:,.0f} IQD\n"
        f"🛠 **أجور الشحن:** {d['fee']:,.0f} IQD\n"
        f"💵 **الواصل:** {d['paid']:,.0f} IQD\n"
        f"🔻 **الباقي:** {d['remaining']:,.0f} IQD\n"
        f"📅 **التاريخ:** {d['date']}\n"
        f"📝 **الملاحظة:** {d['note'] if d['note'] else 'لا يوجد'}\n"
    )
    
    keyboard = [
        [InlineKeyboardButton("📥 تحميل ملف الإكسل", callback_data="download_excel")],
        [InlineKeyboardButton("➕ إضافة حركة جديدة", callback_data="new_entry")]
    ]
    await message.reply_text(response, parse_mode="Markdown", reply_markup=InlineKeyboardMarkup(keyboard))
    return ConversationHandler.END

async def button_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if query.data == "download_excel":
        create_or_load_workbook()
        with open(EXCEL_FILE, "rb") as file:
            await query.message.reply_document(document=file, filename=EXCEL_FILE, caption="📊 ملف إكسل حركات منفذ ضياء كي كارد.")

# ================= =================
# 4. تشغيل التطبيق
# ================= =================
if __name__ == "__main__":
    create_or_load_workbook()
    
    # زيادة زمن الانتظار للاتصال بالسيرفر
    request_config = HTTPXRequest(connect_timeout=30.0, read_timeout=30.0)
    app = ApplicationBuilder().token(BOT_TOKEN).request(request_config).build()

    conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start), CallbackQueryHandler(ask_amount, pattern="^new_entry$")],
        states={
            AMOUNT: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_amount)],
            FEE: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_fee)],
            PAID: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_paid)],
            REMAINING: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_remaining)],
            DATE_CHOICE: [CallbackQueryHandler(date_choice_handler)],
            CUSTOM_DATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_custom_date)],
            NOTE_CHOICE: [CallbackQueryHandler(note_choice_handler)],
            CUSTOM_NOTE: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_custom_note)],
        },
        fallbacks=[CommandHandler("start", start)]
    )

    app.add_handler(conv_handler)
    app.add_handler(CallbackQueryHandler(button_callback))

    print("🤖 البوت يعمل الآن بشكل تفاعلي تام...")
    app.run_polling()
