# KREA by ZhongPeng — Telegram Mini App MVP

## Ishga tushirish (kompyuterda)
1. Python 3.10+ o‘rnating.
2. Terminalda loyiha papkasiga kiring.
3. `pip install -r requirements.txt`
4. `ADMIN_PASSWORD` va `SECRET_KEY` muhit o‘zgaruvchilarini o‘rnating.
5. `python app.py`
6. Brauzerda `http://localhost:5000/admin` ni oching va Excel yuklang.
7. Mijoz katalogi `http://localhost:5000/` manzilida.

Windows PowerShell misoli:
```powershell
$env:ADMIN_PASSWORD="o'zingizning-kuchli-parolingiz"
$env:SECRET_KEY="uzun-tasodifiy-maxfiy-kalit"
pip install -r requirements.txt
python app.py
```

## Kunlik ishlash
Har kuni `/admin` sahifasiga kiring, yangi `.xlsx` faylni yuklang. Yangi fayl eski qoldiq ma'lumotlarini almashtiradi. Mijozlar sahifasi yangilangan qoldiqni ko‘rsatadi.

## Hisoblash
1-sort mavjud = `1级 - 预留1级`
2-sort mavjud = `2级 - 预留2级`
Jami = 1-sort mavjud + 2-sort mavjud.
Manfiy qiymat 0 qilib olinadi. `合计` yakuniy qatori mahsulot sifatida olinmaydi. Bron miqdori mijoz interfeysida ko‘rsatilmaydi.

## Telegramga ulash
Hostingga joylangandan keyin HTTPS domen kerak. Telegram @BotFather ichida bot uchun Menu Button yoki Web App URL sifatida `https://SIZNING-DOMENINGIZ/` manzilini kiriting. Admin yuklash sahifasi `/admin`.

## Muhim
Bu MVP. Ommaviy katalog faqat mahsulot kodi/turi va hisoblangan qoldiqni beradi. Ichki D1/D2 ombor taqsimotlari chiqarilmaydi. Real internetga joylashdan oldin kuchli parollar, HTTPS, zaxira nusxa va hostingdagi doimiy disk sozlanishi shart. Standart admin parolini albatta almashtiring.


## Render sozlamalari
- Build Command: `pip install -r requirements.txt`
- Start Command: `gunicorn app:app`
- Environment Variables: `ADMIN_PASSWORD` (kuchli admin paroli), `SECRET_KEY` (uzun maxfiy kalit).
- Admin sahifasi: `https://SIZNING-DOMENINGIZ/admin`

**Muhim:** Render'ning bepul web service fayl tizimi doimiy emas. Xizmat qayta ishga tushganda yoki qayta deploy bo‘lganda `inventory.json` dagi yuklangan o‘zgarishlar yo‘qolishi mumkin. Doimiy saqlash uchun Render Persistent Disk yoki tashqi ma'lumotlar bazasi kerak.
