import os
import json
import hmac
import uuid
import re
from io import BytesIO
from datetime import datetime, timezone

from flask import (
    Flask, render_template, request, jsonify,
    session, redirect, url_for, flash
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
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "inventory.json")
GALLERY_FILE = os.path.join(BASE_DIR, "gallery.json")
UPLOAD_DIR = os.path.join(BASE_DIR, "static", "uploads")

os.makedirs(UPLOAD_DIR, exist_ok=True)

ALLOWED_IMAGES = {".jpg", ".jpeg", ".png", ".webp"}


def safe_int(value):
    """Excel qiymatini xavfsiz butun songa aylantiradi."""
    try:
        return max(0, int(float(value or 0)))
    except (ValueError, TypeError, OverflowError):
        return 0


def parse_excel(file_obj):
    """
    Excel faylidan mahsulot qoldiqlarini o'qiydi.
    D1...D70 va A1...A6 kabi ustunlar partiya hisoblanadi.
    预留D1 / 预留A1 kabi bron ustunlari partiya sifatida olinmaydi.
    """
    wb = load_workbook(file_obj, data_only=True, read_only=True)
    try:
        ws = wb.active
        headers = [c.value for c in ws[1]]

        required = ["型号", "类型", "1级", "预留1级", "2级", "预留2级"]
        missing = [name for name in required if name not in headers]
        if missing:
            raise ValueError(
                "Excel ustunlari topilmadi: " + ", ".join(missing)
            )

        ix = {name: headers.index(name) for name in required}

        # Faqat D1, D2... yoki A1, A2... shaklidagi aniq ustunlar.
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
                row[ix["类型"]] if len(row) > ix["类型"] and row[ix["类型"]] is not None else ""
            ).strip()

            # Inglizcha va eski interfeys bilan mos Uzbekcha kalitlar
            # birgalikda saqlanadi.
            item = {
                "code": code,
                "type": product_type,
                "first": available1,
                "second": available2,
                "total": available1 + available2,
                "batches": batches,

                "turi": product_type,
                "birinchi": available1,
                "ikkinchi": available2,
                "jami": available1 + available2,
                "partiyalar": batches,
            }

            items.append(item)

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


def load_data():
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

        temporary_file = DATA_FILE + ".tmp"
        with open(temporary_file, "w", encoding="utf-8") as output_file:
            json.dump(data, output_file, ensure_ascii=False)

        os.replace(temporary_file, DATA_FILE)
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

    extension = os.path.splitext(
        secure_filename(uploaded_file.filename)
    )[1].lower()

    if extension not in ALLOWED_IMAGES:
        flash("Faqat JPG, JPEG, PNG yoki WEBP rasmlarini yuklang.")
        return redirect(url_for("admin"))

    os.makedirs(UPLOAD_DIR, exist_ok=True)

    filename = uuid.uuid4().hex + extension
    uploaded_file.save(os.path.join(UPLOAD_DIR, filename))

    gallery_items = load_gallery()
    gallery_items.insert(
        0,
        {
            "id": uuid.uuid4().hex,
            "code": code,
            "size": size,
            "image": "/static/uploads/" + filename,
        },
    )

    save_gallery(gallery_items)
    flash("Mahsulot rasmi galereyaga qo‘shildi.")
    return redirect(url_for("admin"))


@app.post("/admin/gallery/delete/<image_id>")
def gallery_delete(image_id):
    if not session.get("admin"):
        flash("Amal uchun admin sifatida kiring.")
        return redirect(url_for("admin"))

    gallery_items = load_gallery()
    target = next(
        (item for item in gallery_items if item.get("id") == image_id),
        None,
    )

    if target:
        relative_image = target.get("image", "").lstrip("/")
        image_path = os.path.abspath(os.path.join(BASE_DIR, relative_image))
        upload_path = os.path.abspath(UPLOAD_DIR)

        # Faqat static/uploads ichidagi faylni o‘chirishga ruxsat.
        if os.path.commonpath([image_path, upload_path]) == upload_path:
            try:
                os.remove(image_path)
            except OSError:
                pass

        gallery_items = [
            item for item in gallery_items if item.get("id") != image_id
        ]
        save_gallery(gallery_items)
        flash("Rasm o‘chirildi.")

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
