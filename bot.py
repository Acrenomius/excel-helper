import asyncio
import logging
import os
import threading
from http.server import HTTPServer, BaseHTTPRequestHandler
from io import BytesIO

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart
from aiogram.types import Message, BufferedInputFile
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from docx import Document
from pypdf import PdfReader

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

BOT_TOKEN = os.getenv("BOT_TOKEN")
if not BOT_TOKEN:
    raise ValueError("BOT_TOKEN .env faylida bo'lishi shart!")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()


# Render Web Service uchun kichik health-check server
class HealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b"Doc & Excel Bot is running!")


def run_health_server():
    port = int(os.getenv("PORT", 10000))
    server = HTTPServer(("0.0.0.0", port), HealthHandler)
    server.serve_forever()


def process_excel(file_bytes: bytes, filename: str) -> tuple[bytes, str]:
    """Excel faylni tahlil qilib, formatlangan avto-hisobot qaytaradi."""
    wb = load_workbook(BytesIO(file_bytes), data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Excel fayl bo'sh!")

    headers = [str(h) if h is not None else f"Ustun_{i+1}" for i, h in enumerate(rows[0])]
    data_rows = rows[1:]
    total_rows = len(data_rows)
    total_cols = len(headers)

    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = "Avto-Hisobot"

    out_ws.append(["Fayl nomi:", filename])
    out_ws.append(["Varaq (Sheet):", ws.title])
    out_ws.append(["Jami ma'lumot qatorlari:", total_rows])
    out_ws.append(["Jami ustunlar:", total_cols])
    out_ws.append([])

    report_headers = ["Ustun nomi", "To'ldirilgan", "Bo'sh", "Yig'indi", "O'rtacha", "Min", "Max"]
    out_ws.append(report_headers)

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in out_ws[out_ws.max_row]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for col_idx, header in enumerate(headers):
        values = [r[col_idx] for r in data_rows if col_idx < len(r)]
        empty_count = sum(1 for v in values if v is None or str(v).strip() == "")
        numeric_vals = [float(v) for v in values if isinstance(v, (int, float))]

        if numeric_vals:
            out_ws.append([
                header,
                len(numeric_vals),
                empty_count,
                round(sum(numeric_vals), 2),
                round(sum(numeric_vals) / len(numeric_vals), 2),
                round(min(numeric_vals), 2),
                round(max(numeric_vals), 2),
            ])
        else:
            out_ws.append([header, total_rows - empty_count, empty_count, "-", "-", "-", "-"])

    widths = [24, 14, 10, 14, 14, 12, 12]
    for i, w in enumerate(widths, start=1):
        out_ws.column_dimensions[out_ws.cell(row=6, column=i).column_letter].width = w

    out_stream = BytesIO()
    out_wb.save(out_stream)
    out_stream.seek(0)

    caption = (
        f"<b>Excel avto-hisobot tayyor!</b>\n"
        f"Fayl: <code>{filename}</code>\n"
        f"Qatorlar: <b>{total_rows}</b> | Ustunlar: <b>{total_cols}</b>"
    )
    return out_stream.getvalue(), caption


def process_docx_to_excel(file_bytes: bytes, filename: str) -> tuple[bytes, str]:
    """Word (.docx) ichidagi jadvallar va matnlarni Excel (.xlsx) ga o'giradi."""
    doc = Document(BytesIO(file_bytes))
    wb = Workbook()

    if doc.tables:
        ws = wb.active
        ws.title = "Word_Jadval_1"
        for idx, table in enumerate(doc.tables):
            if idx > 0:
                ws = wb.create_sheet(title=f"Word_Jadval_{idx+1}")
            for row in table.rows:
                ws.append([cell.text.strip() for cell in row.cells])
        info = f"Topilgan jadvallar soni: <b>{len(doc.tables)}</b>"
    else:
        ws = wb.active
        ws.title = "Word_Matn"
        ws.append(["#", "Paragraf matni"])
        count = 0
        for p in doc.paragraphs:
            text = p.text.strip()
            if text:
                count += 1
                ws.append([count, text])
        ws.column_dimensions["B"].width = 80
        info = f"Jadval topilmadi. Paragraflar soni: <b>{count}</b>"

    out_stream = BytesIO()
    wb.save(out_stream)
    out_stream.seek(0)

    caption = f"<b>Word → Excel konvertatsiya tayyor!</b>\nFayl: <code>{filename}</code>\n{info}"
    return out_stream.getvalue(), caption


def process_pdf_to_docx(file_bytes: bytes, filename: str) -> tuple[bytes, str]:
    """PDF fayldan matnni ajratib, Word (.docx) hujjatiga o'giradi."""
    reader = PdfReader(BytesIO(file_bytes))
    doc = Document()
    doc.add_heading(filename, level=1)

    total_pages = len(reader.pages)
    for i, page in enumerate(reader.pages, start=1):
        text = (page.extract_text() or "").strip()
        doc.add_heading(f"{i}-sahifa", level=2)
        doc.add_paragraph(text if text else "[Bu sahifada o'qiladigan matn topilmadi]")

    out_stream = BytesIO()
    doc.save(out_stream)
    out_stream.seek(0)

    caption = f"<b>PDF → Word konvertatsiya tayyor!</b>\nFayl: <code>{filename}</code>\nSahifalar: <b>{total_pages}</b>"
    return out_stream.getvalue(), caption


@dp.message(CommandStart())
async def cmd_start(message: Message) -> None:
    await message.answer(
        "Assalomu alaykum! Men <b>PDF / Excel / Word Avto-hisobot & Konverter Bot</b>man.\n\n"
        "Menga istalgan quyidagi fayllardan birini yuboring:\n"
        "• <code>.xlsx</code> → Avtomatik statistika va hisobot Excel fayli\n"
        "• <code>.docx</code> → Jadval va matnlarni Excel (<code>.xlsx</code>) ga o'girish\n"
        "• <code>.pdf</code> → Tahrirlanadigan Word (<code>.docx</code>) ga o'girish",
        parse_mode="HTML",
    )


@dp.message(F.document)
async def handle_document(message: Message) -> None:
    doc = message.document
    filename = doc.file_name or "fayl"
    lower_name = filename.lower()

    if not lower_name.endswith((".xlsx", ".docx", ".pdf")):
        await message.answer(
            "Hozircha faqat <code>.xlsx</code>, <code>.docx</code> yoki <code>.pdf</code> fayllarni qabul qilaman.",
            parse_mode="HTML",
        )
        return

    wait_msg = await message.answer("Fayl qayta ishlanmoqda...")

    try:
        file_info = await bot.get_file(doc.file_id)
        downloaded = await bot.download_file(file_info.file_path)
        file_bytes = downloaded.read()

        if lower_name.endswith(".xlsx"):
            out_bytes, caption = await asyncio.to_thread(process_excel, file_bytes, filename)
            out_name = f"hisobot_{filename}"
        elif lower_name.endswith(".docx"):
            out_bytes, caption = await asyncio.to_thread(process_docx_to_excel, file_bytes, filename)
            out_name = f"{os.path.splitext(filename)[0]}.xlsx"
        else:
            out_bytes, caption = await asyncio.to_thread(process_pdf_to_docx, file_bytes, filename)
            out_name = f"{os.path.splitext(filename)[0]}.docx"

        await message.answer_document(
            BufferedInputFile(out_bytes, filename=out_name),
            caption=caption,
            parse_mode="HTML",
        )
    except Exception as e:
        logging.exception("Fayl qayta ishlashda xatolik: %s", e)
        await message.answer("Faylni qayta ishlashda xatolik yuz berdi. Fayl buzilmaganini tekshiring.")
    finally:
        await wait_msg.delete()


@dp.message()
async def fallback(message: Message) -> None:
    await message.answer(
        "Iltimos, menga <code>.xlsx</code>, <code>.docx</code> yoki <code>.pdf</code> formatidagi fayl yuboring.",
        parse_mode="HTML",
    )


async def main() -> None:
    threading.Thread(target=run_health_server, daemon=True).start()
    logging.info("Doc & Excel Bot ishga tushdi...")
    await dp.start_polling(bot)

class HealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b"Bot is running!")

    def do_HEAD(self):
        self.send_response(200)
        self.end_headers()


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO)
    asyncio.run(main())
