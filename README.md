# KREA by ZhongPeng — Telegram Mini App MVP

## Fayl tuzilishi

- `app.py` — Flask server va Excel yuklash API
- `inventory.json` — dastlabki ombor qoldiqlari
- `templates/index.html` — mijozlar katalogi
- `templates/admin.html` — admin Excel yuklash sahifasi
- `requirements.txt` — Python kutubxonalari
- `Procfile` — Render ishga tushirish buyrug‘i

## Render sozlamalari

- Runtime: Python
- Build command: `pip install -r requirements.txt`
- Start command: `gunicorn app:app`

Environment variables qo‘shing:
- `ADMIN_PASSWORD` — kuchli admin paroli
- `SECRET_KEY` — uzun tasodifiy maxfiy kalit

Admin sahifa: `/admin`
Mijozlar katalogi: `/`

## Excel yangilash

Admin sahifasiga kirib, yangi `.xlsx` faylni yuklang. Excelning birinchi varag‘ida quyidagi ustun nomlari bo‘lishi kerak: `型号`, `类型`, `1级`, `预留1级`, `2级`, `预留2级`.

Mijozlarga 1-sort va 2-sort mavjud qoldig‘i ko‘rsatiladi. Mavjud qoldiq = jami sort qoldig‘i − tegishli bron miqdori. Bron miqdorining o‘zi mijozlarga ko‘rsatilmaydi.

## Muhim

Render bepul xizmatida lokal diskdagi fayllar qayta deploy yoki restartdan keyin saqlanib qolishiga kafolat yo‘q. Doimiy ishlab chiqarish uchun fayllarni tashqi doimiy saqlash xizmatiga ko‘chirish kerak.
