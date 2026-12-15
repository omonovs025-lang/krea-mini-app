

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
