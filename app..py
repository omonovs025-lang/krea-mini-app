import os
import json
import hmac
import uuid
import re
from werkzeug.utils import secure_filename
from io import BytesIO
from datetime import datetime, timezone
from flask import Flask, render_template, request, jsonify, session, redirect, url_for, flash
from openpyxl import load_workbook

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-secret-before-deploying")
app.config.update(
    MAX_CONTENT_LENGTH=20 * 1024 * 1024,  # Excel fayl uchun 20 MB limit
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("RENDER", "").lower() == "true",
)
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "change-me")
BASE_DIR = os.path.dirname(__file__)
DATA_FILE = os.path.join(BASE_DIR, "inventory.json")
GALLERY_FILE = os.path.join(BASE_DIR, "gallery.json")
UPLOAD_DIR = os.path.join(BASE_DIR, "static", "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)
ALLOWED_IMAGES = {".jpg", ".jpeg", ".png", ".webp"}


def parse_excel(file_obj):
    wb = load_workbook(file_obj, data_only=True, read_only=True)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    required = ["型号", "类型", "1级", "预留1级", "2级", "预留2级"]
    missing = [x for x in required if x not in headers]
    if missing:
        raise ValueError("Excel ustunlari topilmadi: " + ", ".join(missing))

    ix = {name: headers.index(name) for name in required}
    # Excel'dagi D1... va A1... ustunlari partiya bo'yicha qoldiqni bildiradi.
    # "预留D1" / "预留A1" bron ustunlari ataylab olinmaydi.
    batch_columns = [(str(h).strip().upper(), i) for i, h in enumerate(headers)
                     if re.fullmatch(r"[DA]\d+", str(h or "").strip(), re.IGNORECASE)]
    items = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        code = row[ix["型号"]] if len(row) > ix["型号"] else None
        if not code or str(code).strip() == "合计":
            continue

        def num(col):
            v = row[ix[col]] if len(row) > ix[col] else 0
            try:
                return max(0, int(float(v or 0)))
            except (ValueError, TypeError):
                return 0

        level1, reserve1 = num("1级"), num("预留1级")
        level2, reserve2 = num("2级"), num("预留2级")
        available1 = max(0, level1 - reserve1)
        available2 = max(0, level2 - reserve2)
        batches = {}
        for batch_name, batch_ix in batch_columns:
            value = row[batch_ix] if len(row) > batch_ix else 0
            try:
                qty = max(0, int(float(value or 0)))
            except (ValueError, TypeError):
                qty = 0
            if qty > 0:
                batches[batch_name] = qty

        items.append({
            "code": str(code).strip(),
            "type": str(row[ix["类型"]] or "").strip(),
            "first": available1,
            "second": available2,
            "total": available1 + available2,
            "batches": batches,
        })

    if not items:
        raise ValueError("Excel faylida mahsulot topilmadi.")
    return items


def load_gallery():
    if not os.path.exists(GALLERY_FILE):
        return []
    try:
        with open(GALLERY_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, json.JSONDecodeError):
        return []


def save_gallery(items):
    tmp = GALLERY_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False)
    os.replace(tmp, GALLERY_FILE)


def load_data():
    if not os.path.exists(DATA_FILE):
        return {"items": [], "updated": None, "filename": None}
    try:
        with open(DATA_FILE, encoding="utf-8") as f:
            return json.load(f)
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
        flash("Admin parolini Render Environment Variables bo‘limida ADMIN_PASSWORD orqali o‘rnating.")
        return redirect(url_for("admin"))
    if hmac.compare_digest(request.form.get("password", ""), ADMIN_PASSWORD):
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

    f = request.files.get("excel")
    if not f or not f.filename:
        flash("Excel fayl tanlanmadi.")
        return redirect(url_for("admin"))
    if not f.filename.lower().endswith((".xlsx", ".xlsm")):
        flash("Faqat .xlsx yoki .xlsm formatidagi Excel faylni tanlang.")
        return redirect(url_for("admin"))

    try:
        items = parse_excel(BytesIO(f.read()))
        data = {
            "items": items,
            "updated": datetime.now(timezone.utc).isoformat(),
            "filename": os.path.basename(f.filename),
        }
        # Avval vaqtinchalik faylga yoziladi, so‘ng atomik tarzda almashtiriladi.
        tmp = DATA_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as out:
            json.dump(data, out, ensure_ascii=False)
        os.replace(tmp, DATA_FILE)
        flash(f"Muvaffaqiyatli! {len(items)} ta mahsulot qoldig‘i yangilandi.")
    except Exception as e:
        flash("Excel o‘qilmadi: " + str(e))
    return redirect(url_for("admin"))


@app.get("/api/gallery")
def gallery_api():
    return jsonify(load_gallery())


@app.post("/admin/gallery/upload")
def gallery_upload():
    if not session.get("admin"):
        flash("Rasm yuklash uchun avval admin sifatida kiring.")
        return redirect(url_for("admin"))
    f = request.files.get("image")
    code = request.form.get("code", "").strip()
    size = request.form.get("size", "").strip()
    if not f or not f.filename or not code:
        flash("Rasm va mahsulot kodi kiritilishi shart.")
        return redirect(url_for("admin"))
    ext = os.path.splitext(secure_filename(f.filename))[1].lower()
    if ext not in ALLOWED_IMAGES:
        flash("Faqat JPG, JPEG, PNG yoki WEBP rasmlarini yuklang.")
        return redirect(url_for("admin"))
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    filename = uuid.uuid4().hex + ext
    f.save(os.path.join(UPLOAD_DIR, filename))
    items = load_gallery()
    items.insert(0, {"id": uuid.uuid4().hex, "code": code, "size": size, "image": "/static/uploads/" + filename})
    save_gallery(items)
    flash("Mahsulot rasmi galereyaga qo‘shildi.")
    return redirect(url_for("admin"))


@app.post("/admin/gallery/delete/<image_id>")
def gallery_delete(image_id):
    if not session.get("admin"):
        flash("Amal uchun admin sifatida kiring.")
        return redirect(url_for("admin"))
    items = load_gallery()
    target = next((x for x in items if x.get("id") == image_id), None)
    if target:
        path = os.path.join(BASE_DIR, target.get("image", "").lstrip("/"))
        # Only delete files inside the app's static uploads folder.
        if os.path.commonpath([os.path.abspath(path), os.path.abspath(UPLOAD_DIR)]) == os.path.abspath(UPLOAD_DIR):
            try:
                os.remove(path)
            except OSError:
                pass
        items = [x for x in items if x.get("id") != image_id]
        save_gallery(items)
        flash("Rasm o‘chirildi.")
    return redirect(url_for("admin"))


@app.get("/health")
def health():
    return jsonify({"status": "ok"})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
