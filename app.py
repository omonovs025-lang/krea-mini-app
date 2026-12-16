import os
import json
import hmac
import uuid
import re
import urllib.request
import urllib.parse
import urllib.error
from io import BytesIO
from datetime import datetime, timezone

from flask import (
    Flask, render_template, request, jsonify,
    session, redirect, url_for, flash, abort
)
from openpyxl import load_workbook
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = os.environ.get(
    "SECRET_KEY",
    "change-this-secret-before-deploying"
)

app.config.update(
    MAX_CONTENT_LENGTH=20 * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("RENDER", "").lower() == "true",
)

ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "change-me")
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
TELEGRAM_WEBHOOK_SECRET = os.environ.get("TELEGRAM_WEBHOOK_SECRET", "").strip()
SUPABASE_URL = os.environ.get("SUPABASE_URL", "").strip().rstrip("/")
SUPABASE_SECRET_KEY = (
    os.environ.get("SUPABASE_SECRET_KEY", "").strip()
    or os.environ.get("SUPABASE_SERVICE_ROLE_KEY", "").strip()
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "inventory.json")
GALLERY_FILE = os.path.join(BASE_DIR, "gallery.json")
UPLOAD_DIR = os.path.join(BASE_DIR, "static", "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

ALLOWED_IMAGES = {".jpg", ".jpeg", ".png", ".webp"}


def telegram_api(method, payload=None):
    """Telegram Bot API ga standart kutubxona orqali so'rov yuboradi."""
    if not TELEGRAM_BOT_TOKEN:
        raise RuntimeError("TELEGRAM_BOT_TOKEN sozlanmagan.")

    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/{method}"
    body = json.dumps(payload or {}).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=20) as response:
        result = json.loads(response.read().decode("utf-8"))

    if not result.get("ok"):
        raise RuntimeError(result.get("description", "Telegram API xatosi"))
    return result.get("result")


def safe_int(value):
    try:
        return max(0, int(float(value or 0)))
    except (ValueError, TypeError, OverflowError):
        return 0


def parse_excel(file_obj):
    wb = load_workbook(file_obj, data_only=True, read_only=True)
    try:
        ws = wb.active
        headers = [cell.value for cell in ws[1]]

        required = ["型号", "类型", "1级", "预留1级", "2级", "预留2级"]
        missing = [name for name in required if name not in headers]
        if missing:
            raise ValueError(
                "Excel ustunlari topilmadi: " + ", ".join(missing)
            )

        ix = {name: headers.index(name) for name in required}
        batch_columns = []

        for index, header in enumerate(headers):
            header_text = str(header or "").strip().upper()
            if re.fullmatch(r"[DA]\d+", header_text):
                batch_columns.append((header_text, index))

        items = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            code_value = row[ix["型号"]] if len(row) > ix["型号"] else None
            if not code_value:
                continue

            code = str(code_value).strip()
            if not code or code == "合计":
                continue

            def get_value(column_name):
                column_index = ix[column_name]
                value = row[column_index] if len(row) > column_index else 0
                return safe_int(value)

            level1 = get_value("1级")
            reserve1 = get_value("预留1级")
            level2 = get_value("2级")
            reserve2 = get_value("预留2级")

            available1 = max(0, level1 - reserve1)
            available2 = max(0, level2 - reserve2)

            batches = {}
            for batch_name, batch_index in batch_columns:
                value = row[batch_index] if len(row) > batch_index else 0
                quantity = safe_int(value)
                if quantity > 0:
                    batches[batch_name] = quantity

            product_type = str(
                row[ix["类型"]]
                if len(row) > ix["类型"] and row[ix["类型"]] is not None
                else ""
            ).strip()

            items.append({
                "code": code,
                "type": product_type,
                "first": available1,
                "second": available2,
                "total": available1 + available2,
                "batches": batches,
                # Eski frontend versiyalari bilan moslik:
                "turi": product_type,
                "birinchi": available1,
                "ikkinchi": available2,
                "jami": available1 + available2,
                "partiyalar": batches,
            })

        if not items:
            raise ValueError("Excel faylida mahsulot topilmadi.")
        return items
    finally:
        wb.close()


def load_gallery():
    if not os.path.exists(GALLERY_FILE):
        return []
    try:
        with open(GALLERY_FILE, "r", encoding="utf-8") as file:
            data = json.load(file)
            return data if isinstance(data, list) else []
    except (OSError, json.JSONDecodeError):
        return []


def save_gallery(items):
    temporary_file = GALLERY_FILE + ".tmp"
    with open(temporary_file, "w", encoding="utf-8") as file:
        json.dump(items, file, ensure_ascii=False)
    os.replace(temporary_file, GALLERY_FILE)


def supabase_request(method, path, payload=None, prefer=None):
    """Supabase REST API bilan server tomonida xavfsiz aloqa."""
    if not SUPABASE_URL or not SUPABASE_SECRET_KEY:
        raise RuntimeError("SUPABASE_URL yoki SUPABASE_SECRET_KEY sozlanmagan.")

    url = SUPABASE_URL + "/rest/v1/" + path.lstrip("/")
    headers = {
        "apikey": SUPABASE_SECRET_KEY,
        "Authorization": "Bearer " + SUPABASE_SECRET_KEY,
        "Content-Type": "application/json",
    }
    if prefer:
        headers["Prefer"] = prefer
    body = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=25) as response:
            raw = response.read().decode("utf-8")
            return json.loads(raw) if raw else None
    except urllib.error.HTTPError as error:
        details = error.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Supabase API xatosi ({error.code}): {details}") from error


def load_data():
    if SUPABASE_URL and SUPABASE_SECRET_KEY:
        rows = supabase_request("GET", "inventory?select=data& id=eq.1".replace(" ", ""))
        if rows:
            data = rows[0].get("data") or {}
            return data if isinstance(data, dict) else {
                "items": [], "updated": None, "filename": None
            }
        return {"items": [], "updated": None, "filename": None}

    if not os.path.exists(DATA_FILE):
        return {"items": [], "updated": None, "filename": None}
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as file:
            data = json.load(file)
            return data if isinstance(data, dict) else {
                "items": [], "updated": None, "filename": None
            }
    except (OSError, json.JSONDecodeError):
        return {"items": [], "updated": None, "filename": None}


def save_data(data):
    if SUPABASE_URL and SUPABASE_SECRET_KEY:
        supabase_request(
            "POST",
            "inventory?on_conflict=id",
            {"id": 1, "data": data, "updated_at": datetime.now(timezone.utc).isoformat()},
            prefer="resolution=merge-duplicates,return=minimal",
        )
        return

    temporary_file = DATA_FILE + ".tmp"
    with open(temporary_file, "w", encoding="utf-8") as output_file:
        json.dump(data, output_file, ensure_ascii=False)
    os.replace(temporary_file, DATA_FILE)


def save_telegram_photo(product_code, file_id, message_id, caption=""):
    """Kanal rasmini mahsulot kodi bilan gallery.json ga yozadi."""
    gallery = load_gallery()
    image_url = "/telegram/image/" + urllib.parse.quote(file_id, safe="")

    # Shu kod avvaldan bo'lsa, yangi rasm bilan yangilanadi.
    gallery = [item for item in gallery if item.get("code", "").upper() != product_code.upper()]
    gallery.insert(0, {
        "id": "tg_" + uuid.uuid4().hex,
        "code": product_code,
        "size": "",
        "image": image_url,
        "source": "telegram",
        "file_id": file_id,
        "message_id": message_id,
        "caption": caption,
    })
    save_gallery(gallery)


def extract_product_code(caption):
    # Masalan: W12DE2144, W12F541, A12F000.
    match = re.search(r"\b[A-Z]\d{1,3}[A-Z0-9]{2,}\b", (caption or "").upper())
    return match.group(0) if match else None


@app.errorhandler(413)
def too_large(_error):
    flash("Fayl hajmi 20 MB dan oshmasligi kerak.")
    return redirect(url_for("admin"))


@app.get("/")
def home():
    return render_template("index.html")


@app.get("/api/inventory")
def inventory():
    return jsonify(load_data())


@app.get("/admin")
def admin():
    data = load_data()
    return render_template(
        "admin.html",
        logged=session.get("admin", False),
        item_count=len(data.get("items", [])),
        updated=data.get("updated"),
        filename=data.get("filename"),
        gallery=load_gallery(),
    )


@app.post("/admin/login")
def login():
    if not ADMIN_PASSWORD or ADMIN_PASSWORD == "change-me":
        flash(
            "Admin parolini Render Environment Variables bo‘limida "
            "ADMIN_PASSWORD orqali o‘rnating."
        )
        return redirect(url_for("admin"))

    entered_password = request.form.get("password", "")
    if hmac.compare_digest(entered_password, ADMIN_PASSWORD):
        session["admin"] = True
        return redirect(url_for("admin"))

    flash("Parol noto‘g‘ri.")
    return redirect(url_for("admin"))


@app.post("/admin/logout")
def logout():
    session.pop("admin", None)
    return redirect(url_for("admin"))


@app.post("/admin/upload")
def upload():
    if not session.get("admin"):
        flash("Excel yuklash uchun avval admin sifatida kiring.")
        return redirect(url_for("admin"))

    uploaded_file = request.files.get("excel")
    if not uploaded_file or not uploaded_file.filename:
        flash("Excel fayl tanlanmadi.")
        return redirect(url_for("admin"))

    if not uploaded_file.filename.lower().endswith((".xlsx", ".xlsm")):
        flash("Faqat .xlsx yoki .xlsm formatidagi Excel faylni tanlang.")
        return redirect(url_for("admin"))

    try:
        items = parse_excel(BytesIO(uploaded_file.read()))
        data = {
            "items": items,
            "updated": datetime.now(timezone.utc).isoformat(),
            "filename": os.path.basename(uploaded_file.filename),
        }
        save_data(data)
        flash(f"Muvaffaqiyatli! {len(items)} ta mahsulot qoldig‘i yangilandi.")
    except Exception as error:
        flash("Excel o‘qilmadi: " + str(error))

    return redirect(url_for("admin"))


@app.get("/api/gallery")
def gallery_api():
    return jsonify(load_gallery())


@app.post("/admin/gallery/upload")
def gallery_upload():
    if not session.get("admin"):
        flash("Rasm yuklash uchun avval admin sifatida kiring.")
        return redirect(url_for("admin"))

    uploaded_file = request.files.get("image")
    code = request.form.get("code", "").strip()
    size = request.form.get("size", "").strip()

    if not uploaded_file or not uploaded_file.filename or not code:
        flash("Rasm va mahsulot kodi kiritilishi shart.")
        return redirect(url_for("admin"))

    extension = os.path.splitext(secure_filename(uploaded_file.filename))[1].lower()
    if extension not in ALLOWED_IMAGES:
        flash("Faqat JPG, JPEG, PNG yoki WEBP rasmlarini yuklang.")
        return redirect(url_for("admin"))

    filename = uuid.uuid4().hex + extension
    uploaded_file.save(os.path.join(UPLOAD_DIR, filename))

    gallery = load_gallery()
    gallery.insert(0, {
        "id": uuid.uuid4().hex,
        "code": code,
        "size": size,
        "image": "/static/uploads/" + filename,
        "source": "upload",
    })
    save_gallery(gallery)
    flash("Mahsulot rasmi galereyaga qo‘shildi.")
    return redirect(url_for("admin"))


@app.post("/admin/gallery/delete/<image_id>")
def gallery_delete(image_id):
    if not session.get("admin"):
        flash("Amal uchun admin sifatida kiring.")
        return redirect(url_for("admin"))

    gallery = load_gallery()
    target = next((item for item in gallery if item.get("id") == image_id), None)

    if target:
        # Telegram kanalidan kelgan rasm Telegram'da qoladi.
        if target.get("source") != "telegram":
            relative_image = target.get("image", "").lstrip("/")
            image_path = os.path.abspath(os.path.join(BASE_DIR, relative_image))
            upload_path = os.path.abspath(UPLOAD_DIR)

            if os.path.commonpath([image_path, upload_path]) == upload_path:
                try:
                    os.remove(image_path)
                except OSError:
                    pass

        gallery = [item for item in gallery if item.get("id") != image_id]
        save_gallery(gallery)
        flash("Rasm galereyadan o‘chirildi.")

    return redirect(url_for("admin"))


@app.post("/telegram/webhook")
def telegram_webhook():
    if TELEGRAM_WEBHOOK_SECRET:
        received_secret = request.headers.get("X-Telegram-Bot-Api-Secret-Token", "")
        if not hmac.compare_digest(received_secret, TELEGRAM_WEBHOOK_SECRET):
            abort(403)

    update = request.get_json(silent=True) or {}

    # Shaxsiy chatda /start yuborilganda bot javob beradi.
    message = update.get("message")
    if message:
        text = (message.get("text") or "").strip()
        chat_id = (message.get("chat") or {}).get("id")
        if text.startswith("/start") and chat_id and TELEGRAM_BOT_TOKEN:
            try:
                telegram_api("sendMessage", {
                    "chat_id": chat_id,
                    "text": (
                        "Assalomu alaykum! KREA by ZhongPeng rasm boti ishlayapti. "
                        "Mahsulot rasmini kanalga mahsulot kodi bilan joylang."
                    ),
                })
            except Exception:
                app.logger.exception("Telegram /start javobini yuborib bo‘lmadi.")

    # Kanalga joylangan rasmni qabul qilish.
    channel_post = update.get("channel_post")
    if channel_post:
        photos = channel_post.get("photo") or []
        caption = channel_post.get("caption") or ""
        product_code = extract_product_code(caption)

        if photos and product_code:
            largest_photo = max(photos, key=lambda photo: photo.get("file_size", 0))
            save_telegram_photo(
                product_code=product_code,
                file_id=largest_photo["file_id"],
                message_id=channel_post.get("message_id"),
                caption=caption,
            )
            app.logger.info("Telegram kanal rasmi saqlandi: %s", product_code)
        elif photos:
            app.logger.warning(
                "Kanal rasmi olindi, lekin caption ichidan mahsulot kodi topilmadi."
            )

    return jsonify({"ok": True})


@app.get("/telegram/image/<path:file_id>")
def telegram_image(file_id):
    """Telegram file_id ni brauzer ko'ra oladigan rasm URL manziliga yo'naltiradi."""
    if not TELEGRAM_BOT_TOKEN:
        abort(503)

    try:
        result = telegram_api("getFile", {"file_id": file_id})
        file_path = result.get("file_path")
        if not file_path:
            abort(404)

        image_url = (
            f"https://api.telegram.org/file/bot{TELEGRAM_BOT_TOKEN}/"
            + urllib.parse.quote(file_path, safe="/")
        )
        from flask import redirect as flask_redirect
        return flask_redirect(image_url, code=302)
    except urllib.error.HTTPError:
        abort(404)
    except Exception:
        app.logger.exception("Telegram rasmini olishda xato.")
        abort(502)


@app.get("/admin/telegram/setup")
def telegram_setup():
    if not session.get("admin"):
        return redirect(url_for("admin"))

    if not TELEGRAM_BOT_TOKEN:
        flash("TELEGRAM_BOT_TOKEN Render Environment’da sozlanmagan.")
        return redirect(url_for("admin"))

    base_url = os.environ.get("RENDER_EXTERNAL_URL", "").rstrip("/")
    if not base_url:
        base_url = request.url_root.rstrip("/")

    webhook_url = base_url + "/telegram/webhook"
    payload = {
        "url": webhook_url,
        "allowed_updates": ["message", "channel_post"],
        "drop_pending_updates": False,
    }
    if TELEGRAM_WEBHOOK_SECRET:
        payload["secret_token"] = TELEGRAM_WEBHOOK_SECRET

    try:
        telegram_api("setWebhook", payload)
        flash("Telegram webhook muvaffaqiyatli sozlandi. Endi botni sinab ko‘ring.")
    except Exception as error:
        app.logger.exception("Webhook sozlashda xato.")
        flash("Webhook sozlanmadi: " + str(error))

    return redirect(url_for("admin"))


@app.get("/health")
def health():
    return jsonify({"status": "ok"})


if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=False,
    )
