# PDF / Excel / Word Avto-hisobot & Konverter Bot

Telegram bot (aiogram 3, openpyxl, python-docx, pypdf). Foydalanuvchidan `.xlsx`, `.docx` va `.pdf` fayllarni qabul qilib, ularni avtomatik tahlil qiladi yoki boshqa formatga o'girib qaytaradi.

## Imkoniyatlari
- Excel (`.xlsx`) -> Avto-hisobot (`.xlsx`): qator/ustunlar soni, bo'sh kataklar, sonli ustunlar bo'yicha yig'indi, o'rtacha, min/max statistikasi.
- Word (`.docx`) -> Excel (`.xlsx`): hujjatdagi jadvallarni (yoki matn paragraflarini) Excel faylga ko'chiradi.
- PDF (`.pdf`) -> Word (`.docx`): PDF matnini ajratib, tahrirlanadigan Word hujjatiga o'giradi.

## Ishga tushirish (Local)
1. Virtual muhit yarating: `python3 -m venv .venv` va `source .venv/bin/activate`
2. Kutubxonalarni o'rnating: `pip install -r requirements.txt`
3. `.env.example` dan `.env` nusxa oling va `BOT_TOKEN` ni yozing: `cp .env.example .env`
4. Botni ishga tushiring: `python bot.py`

## Render'da deploy qilish
- Build Command: `pip install -r requirements.txt`
- Start Command: `python bot.py`
- Environment Variable: `BOT_TOKEN`
