import os
import re
import sqlite3
from datetime import datetime
from pathlib import Path
from flask import Flask, flash, g, redirect, render_template, request, send_from_directory, url_for
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from database import BASE_DIR, DATABASE_PATH, get_db_connection

app = Flask(__name__)
app.secret_key = os.environ.get("SMARTPOS_SECRET_KEY", "smartpos-development-key")
EXPORT_DIR = BASE_DIR / "exports"
BACKUP_DIR = BASE_DIR / "backups"
EXPORT_DIR.mkdir(exist_ok=True)
BACKUP_DIR.mkdir(exist_ok=True)

ALLOWED_PAYMENT_METHODS = {"Tunai", "QRIS", "Debit"}
ALLOWED_TX_STATUS = {"SELESAI", "DIBATALKAN"}
DEFAULT_STORE = {
    "nama_toko": "SmartPOS Nusantara",
    "tagline": "Point of Sale Cepat & Akurat",
    "alamat": "Jl. Merdeka No. 10, Bandung",
    "telepon": "0812-3456-7890",
    "pesan_struk": "Terima kasih telah berbelanja di toko kami!",
    "batas_stok_rendah": 5,
}


def rupiah(value):
    """Format integer menjadi string mata uang Rupiah."""
    angka = int(value or 0)
    prefix = "-Rp" if angka < 0 else "Rp"
    return f"{prefix}{abs(angka):,}".replace(",", ".")


def format_timestamp(ts):
    """Format unix timestamp file backup menjadi tanggal yang mudah dibaca."""
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")


app.jinja_env.filters["rupiah"] = rupiah
app.jinja_env.filters["format_ts"] = format_timestamp


def read_int(form, field, label, minimum=0, maximum=None):
    """Membaca dan memvalidasi input bilangan bulat dari form."""
    raw = str(form.get(field, "")).strip()
    if raw == "":
        raise ValueError(f"{label} wajib diisi.")
    try:
        value = int(raw)
    except (TypeError, ValueError):
        raise ValueError(f"{label} harus berupa angka bulat.")
    if value < minimum:
        raise ValueError(f"{label} minimal bernilai {minimum}.")
    if maximum is not None and value > maximum:
        raise ValueError(f"{label} maksimal bernilai {maximum}.")
    return value


def read_optional_int(args, field, label, minimum=0):
    """Membaca input integer opsional dari query string."""
    raw = str(args.get(field, "")).strip()
    if raw == "":
        return None
    try:
        value = int(raw)
        if value < minimum:
            raise ValueError
        return value
    except (TypeError, ValueError):
        raise ValueError(f"{label} harus berupa angka minimal {minimum}.")


def get_store_settings(db=None):
    """Mengambil profil toko dan pengaturan aplikasi dari tabel pengaturan_toko."""
    own_conn = db is None
    conn = get_db_connection() if own_conn else db
    try:
        row = conn.execute("SELECT * FROM pengaturan_toko WHERE id = 1").fetchone()
        return dict(row) if row else dict(DEFAULT_STORE)
    except sqlite3.OperationalError:
        return dict(DEFAULT_STORE)
    finally:
        if own_conn:
            conn.close()


@app.context_processor
def inject_global_context():
    """Menyuntikkan profil toko ke seluruh template Jinja2."""
    if "store_settings" not in g:
        g.store_settings = get_store_settings()
    return {"store": g.store_settings}


def log_stock_movement(
    db,
    produk_id,
    kode_produk,
    nama_produk,
    tipe,
    jumlah,
    stok_sebelum,
    stok_sesudah,
    referensi="",
    keterangan="",
):
    """Mencatat histori mutasi stok masuk/keluar ke tabel riwayat_stok."""
    # MATERI 3: INSERT parameterized query untuk audit trail stok
    db.execute(
        """INSERT INTO riwayat_stok
        (produk_id, kode_produk, nama_produk, tipe, jumlah, stok_sebelum, stok_sesudah, referensi, keterangan, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            produk_id,
            kode_produk,
            nama_produk,
            tipe,
            jumlah,
            stok_sebelum,
            stok_sesudah,
            referensi,
            keterangan,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ),
    )


@app.route("/")
def dashboard():
    db = get_db_connection()
    store = get_store_settings(db)
    low_limit = int(store.get("batas_stok_rendah", 5))

    # MATERI 4 & 8: Agregasi COUNT dan SUM untuk ringkasan produk
    stats = db.execute(
        "SELECT COUNT(*) AS total_produk, COALESCE(SUM(stok), 0) AS total_stok FROM produk"
    ).fetchone()

    today = datetime.now().strftime("%Y-%m-%d")
    # Hanya menghitung transaksi berstatus SELESAI agar transaksi batal tidak ikut terhitung
    today_stats = db.execute(
        """SELECT COUNT(*) AS jumlah, COALESCE(SUM(total_harga), 0) AS pendapatan
        FROM transaksi
        WHERE date(tanggal_transaksi) = ? AND status = 'SELESAI'""",
        (today,),
    ).fetchone()

    # MATERI 10: INNER JOIN produk dan kategori untuk daftar stok menipis
    low_stock = db.execute(
        """SELECT p.*, k.nama_kategori
        FROM produk p
        INNER JOIN kategori k ON k.id = p.kategori_id
        WHERE p.stok <= ?
        ORDER BY p.stok ASC, p.nama_produk ASC""",
        (low_limit,),
    ).fetchall()

    # Lima transaksi terbaru
    latest = db.execute(
        "SELECT * FROM transaksi ORDER BY tanggal_transaksi DESC, id DESC LIMIT 5"
    ).fetchall()

    # PENGEMBANGAN #2: Lima produk terlaris menggunakan SUM(), GROUP BY, ORDER BY, dan LIMIT
    top_products = db.execute(
        """SELECT d.produk_id, d.nama_produk, COALESCE(p.kode_produk, '-') AS kode_produk,
               SUM(d.jumlah) AS total_terjual,
               SUM(d.subtotal) AS total_omzet
        FROM detail_transaksi d
        INNER JOIN transaksi t ON t.id = d.transaksi_id
        LEFT JOIN produk p ON p.id = d.produk_id
        WHERE t.status = 'SELESAI'
        GROUP BY d.produk_id, d.nama_produk
        ORDER BY total_terjual DESC, total_omzet DESC
        LIMIT 5"""
    ).fetchall()

    # PENGEMBANGAN #3: Ringkasan dan grafik pendapatan harian (7 hari terakhir aktif)
    daily_rows = db.execute(
        """SELECT date(tanggal_transaksi) AS tanggal,
               COUNT(*) AS jumlah_transaksi,
               COALESCE(SUM(total_harga), 0) AS pendapatan
        FROM transaksi
        WHERE status = 'SELESAI'
        GROUP BY date(tanggal_transaksi)
        ORDER BY tanggal DESC
        LIMIT 7"""
    ).fetchall()
    daily_revenue = list(reversed(daily_rows))
    max_revenue = max((row["pendapatan"] for row in daily_revenue), default=0)

    db.close()
    return render_template(
        "dashboard.html",
        stats=stats,
        today_stats=today_stats,
        low_stock=low_stock,
        low_limit=low_limit,
        latest=latest,
        top_products=top_products,
        daily_revenue=daily_revenue,
        max_revenue=max_revenue,
    )


@app.route("/kategori")
def kategori():
    db = get_db_connection()
    # LEFT JOIN dan GROUP BY untuk menghitung jumlah produk per kategori
    rows = db.execute(
        """SELECT k.*, COUNT(p.id) AS jumlah_produk
        FROM kategori k
        LEFT JOIN produk p ON p.kategori_id = k.id
        GROUP BY k.id
        ORDER BY k.nama_kategori ASC"""
    ).fetchall()
    db.close()
    return render_template("kategori.html", categories=rows)


@app.post("/kategori/tambah")
def kategori_tambah():
    name = request.form.get("nama_kategori", "").strip()
    if not name or len(name) > 60:
        flash("Nama kategori wajib diisi (maksimal 60 karakter).", "danger")
        return redirect(url_for("kategori"))

    db = get_db_connection()
    try:
        db.execute("INSERT INTO kategori (nama_kategori) VALUES (?)", (name,))
        db.commit()
        flash("Kategori berhasil ditambahkan.", "success")
    except sqlite3.IntegrityError:
        flash("Nama kategori sudah digunakan.", "danger")
    finally:
        db.close()
    return redirect(url_for("kategori"))


@app.post("/kategori/edit/<int:category_id>")
def kategori_edit(category_id):
    name = request.form.get("nama_kategori", "").strip()
    if not name or len(name) > 60:
        flash("Nama kategori wajib diisi (maksimal 60 karakter).", "danger")
        return redirect(url_for("kategori"))

    db = get_db_connection()
    try:
        updated = db.execute(
            "UPDATE kategori SET nama_kategori = ? WHERE id = ?",
            (name, category_id),
        )
        if updated.rowcount == 0:
            flash("Kategori tidak ditemukan.", "danger")
        else:
            db.commit()
            flash("Kategori berhasil diubah.", "success")
    except sqlite3.IntegrityError:
        flash("Nama kategori sudah digunakan.", "danger")
    finally:
        db.close()
    return redirect(url_for("kategori"))


@app.post("/kategori/hapus/<int:category_id>")
def kategori_hapus(category_id):
    db = get_db_connection()
    used = db.execute(
        "SELECT COUNT(*) AS jumlah FROM produk WHERE kategori_id = ?",
        (category_id,),
    ).fetchone()["jumlah"]
    if used:
        flash("Kategori tidak dapat dihapus karena masih digunakan produk.", "danger")
    else:
        db.execute("DELETE FROM kategori WHERE id = ?", (category_id,))
        db.commit()
        flash("Kategori berhasil dihapus.", "success")
    db.close()
    return redirect(url_for("kategori"))


def product_form(product=None, form_data=None):
    db = get_db_connection()
    categories = db.execute("SELECT * FROM kategori ORDER BY nama_kategori ASC").fetchall()
    db.close()
    return render_template("produk_form.html", product=product, categories=categories, form_data=form_data)


@app.route("/produk")
def produk():
    keyword = request.args.get("q", "").strip()
    category = request.args.get("kategori", "").strip()
    supplier = request.args.get("supplier", "").strip()
    low = request.args.get("stok_rendah", "").strip()
    sort = request.args.get("sort", "nama").strip()
    harga_min_raw = request.args.get("harga_min", "").strip()
    harga_max_raw = request.args.get("harga_max", "").strip()

    allowed_sort = {
        "nama": "p.nama_produk ASC",
        "harga_asc": "p.harga ASC",
        "harga_desc": "p.harga DESC",
        "stok": "p.stok ASC, p.nama_produk ASC",
        "terbaru": "p.id DESC",
    }

    db = get_db_connection()
    store = get_store_settings(db)
    low_limit = int(store.get("batas_stok_rendah", 5))

    clauses, params = [], []
    if keyword:
        # Pencarian parameterized LIKE pada kode, nama produk, dan supplier
        clauses.append("(p.kode_produk LIKE ? OR p.nama_produk LIKE ? OR p.supplier LIKE ?)")
        like_term = f"%{keyword}%"
        params.extend([like_term, like_term, like_term])

    if category.isdigit():
        clauses.append("p.kategori_id = ?")
        params.append(int(category))

    if supplier:
        clauses.append("p.supplier = ?")
        params.append(supplier)

    if low:
        clauses.append("p.stok <= ?")
        params.append(low_limit)

    # PENGEMBANGAN #1: Filter produk berdasarkan rentang harga
    try:
        harga_min = read_optional_int(request.args, "harga_min", "Harga minimum", 0)
        harga_max = read_optional_int(request.args, "harga_max", "Harga maksimum", 0)
        if harga_min is not None and harga_max is not None and harga_min > harga_max:
            raise ValueError("Harga minimum tidak boleh melebihi harga maksimum.")
        if harga_min is not None:
            clauses.append("p.harga >= ?")
            params.append(harga_min)
        if harga_max is not None:
            clauses.append("p.harga <= ?")
            params.append(harga_max)
    except ValueError as err:
        flash(str(err), "warning")

    sql = """SELECT p.*, k.nama_kategori
             FROM produk p
             INNER JOIN kategori k ON p.kategori_id = k.id"""
    if clauses:
        sql += " WHERE " + " AND ".join(clauses)
    sql += " ORDER BY " + allowed_sort.get(sort, allowed_sort["nama"])

    products = db.execute(sql, params).fetchall()
    categories = db.execute("SELECT * FROM kategori ORDER BY nama_kategori ASC").fetchall()
    suppliers = db.execute(
        "SELECT DISTINCT supplier FROM produk WHERE supplier != '' AND supplier != '-' ORDER BY supplier ASC"
    ).fetchall()
    db.close()

    return render_template(
        "produk.html",
        products=products,
        categories=categories,
        suppliers=[s["supplier"] for s in suppliers],
        q=keyword,
        selected_category=category,
        selected_supplier=supplier,
        low=low,
        low_limit=low_limit,
        sort=sort,
        harga_min=harga_min_raw,
        harga_max=harga_max_raw,
    )


@app.route("/produk/tambah", methods=["GET", "POST"])
def produk_tambah():
    if request.method == "GET":
        return product_form()

    code = request.form.get("kode_produk", "").strip().upper()
    name = request.form.get("nama_produk", "").strip()
    supplier = request.form.get("supplier", "").strip() or "-"
    db = None
    try:
        if not code or not re.fullmatch(r"[A-Za-z0-9_-]{2,30}", code):
            raise ValueError("Kode produk wajib diisi (2-30 karakter huruf/angka/-/_ tanpa spasi).")
        if not name or len(name) > 100:
            raise ValueError("Nama produk wajib diisi (maksimal 100 karakter).")
        if len(supplier) > 80:
            raise ValueError("Nama supplier/merek maksimal 80 karakter.")

        category = read_int(request.form, "kategori_id", "Kategori", 1)
        price = read_int(request.form, "harga", "Harga", 0)
        stock = read_int(request.form, "stok", "Stok", 0)

        db = get_db_connection()
        db.execute("BEGIN IMMEDIATE")
        cursor = db.execute(
            """INSERT INTO produk (kode_produk, nama_produk, supplier, kategori_id, harga, stok)
            VALUES (?, ?, ?, ?, ?, ?)""",
            (code, name, supplier, category, price, stock),
        )
        if stock > 0:
            log_stock_movement(
                db,
                cursor.lastrowid,
                code,
                name,
                "MASUK",
                stock,
                0,
                stock,
                referensi="TAMBAH-PRODUK",
                keterangan="Stok awal saat tambah produk",
            )
        db.commit()
        flash("Produk berhasil ditambahkan.", "success")
        return redirect(url_for("produk"))
    except (ValueError, sqlite3.IntegrityError) as error:
        if db is not None:
            db.rollback()
        message = (
            "Kode produk sudah digunakan atau kategori tidak valid."
            if isinstance(error, sqlite3.IntegrityError)
            else str(error)
        )
        flash("Gagal menambah produk: " + message, "danger")
        return product_form(form_data=request.form)
    finally:
        if db is not None:
            db.close()


@app.route("/produk/edit/<int:product_id>", methods=["GET", "POST"])
def produk_edit(product_id):
    db = get_db_connection()
    product = db.execute("SELECT * FROM produk WHERE id = ?", (product_id,)).fetchone()
    if not product:
        db.close()
        flash("Produk tidak ditemukan.", "danger")
        return redirect(url_for("produk"))

    if request.method == "GET":
        db.close()
        return product_form(product)

    try:
        name = request.form.get("nama_produk", "").strip()
        supplier = request.form.get("supplier", "").strip() or "-"
        if not name or len(name) > 100:
            raise ValueError("Nama produk wajib diisi (maksimal 100 karakter).")
        if len(supplier) > 80:
            raise ValueError("Nama supplier/merek maksimal 80 karakter.")

        category = read_int(request.form, "kategori_id", "Kategori", 1)
        price = read_int(request.form, "harga", "Harga", 0)
        stock = read_int(request.form, "stok", "Stok", 0)

        db.execute("BEGIN IMMEDIATE")
        old_stock = product["stok"]
        db.execute(
            """UPDATE produk
            SET nama_produk = ?, supplier = ?, kategori_id = ?, harga = ?, stok = ?
            WHERE id = ?""",
            (name, supplier, category, price, stock, product_id),
        )
        # Catat selisih stok apabila stok diubah melalui form edit
        if stock != old_stock:
            diff = abs(stock - old_stock)
            tipe = "MASUK" if stock > old_stock else "KELUAR"
            log_stock_movement(
                db,
                product_id,
                product["kode_produk"],
                name,
                tipe,
                diff,
                old_stock,
                stock,
                referensi="EDIT-PRODUK",
                keterangan="Penyesuaian stok melalui edit produk",
            )
        db.commit()
        flash("Produk berhasil diubah.", "success")
        return redirect(url_for("produk"))
    except (ValueError, sqlite3.IntegrityError) as error:
        db.rollback()
        message = (
            "Kategori tidak valid."
            if isinstance(error, sqlite3.IntegrityError)
            else str(error)
        )
        flash("Gagal mengubah produk: " + message, "danger")
        return product_form(product, form_data=request.form)
    finally:
        db.close()


@app.post("/produk/hapus/<int:product_id>")
def produk_hapus(product_id):
    db = get_db_connection()
    try:
        deleted = db.execute("DELETE FROM produk WHERE id = ?", (product_id,))
        if deleted.rowcount == 0:
            flash("Produk tidak ditemukan.", "warning")
        else:
            db.commit()
            flash("Produk berhasil dihapus.", "success")
    except sqlite3.IntegrityError:
        db.rollback()
        flash("Produk tidak dapat dihapus karena memiliki riwayat transaksi.", "danger")
    finally:
        db.close()
    return redirect(url_for("produk"))


@app.route("/kasir")
def kasir():
    db = get_db_connection()
    products = db.execute(
        """SELECT p.*, k.nama_kategori
        FROM produk p
        INNER JOIN kategori k ON k.id = p.kategori_id
        WHERE p.stok > 0
        ORDER BY p.nama_produk ASC"""
    ).fetchall()
    categories = db.execute("SELECT * FROM kategori ORDER BY nama_kategori ASC").fetchall()
    db.close()
    return render_template("kasir.html", products=products, categories=categories)


@app.post("/kasir/checkout")
def checkout():
    db = None
    try:
        items = request.form.get("items", "").strip()
        payment = read_int(request.form, "jumlah_bayar", "Jumlah bayar", 0)

        payment_method = request.form.get("metode_pembayaran", "Tunai").strip()
        if payment_method not in ALLOWED_PAYMENT_METHODS:
            raise ValueError("Metode pembayaran tidak valid.")

        # PENGEMBANGAN #4: Validasi tipe dan nilai diskon di backend
        discount_type = request.form.get("diskon_tipe", "nominal").strip()
        discount_raw = str(request.form.get("diskon_nilai", "0")).strip()
        discount_value = int(discount_raw) if discount_raw != "" else 0
        if discount_value < 0:
            raise ValueError("Diskon tidak boleh bernilai negatif.")
        if discount_type not in {"nominal", "persen"}:
            raise ValueError("Tipe diskon tidak valid.")

        requested = {}
        for part in items.split(","):
            if part.strip():
                if ":" not in part:
                    raise ValueError("Format item keranjang tidak valid.")
                pid_str, qty_str = part.split(":", 1)
                pid, qty = int(pid_str), int(qty_str)
                requested[pid] = requested.get(pid, 0) + qty

        if not requested:
            raise ValueError("Keranjang masih kosong.")
        if any(qty <= 0 for qty in requested.values()):
            raise ValueError("Jumlah pembelian harus lebih dari 0.")

        db = get_db_connection()
        # MATERI 11: BEGIN IMMEDIATE mengunci penulisan agar stok aman dari race condition
        db.execute("BEGIN IMMEDIATE")

        verified = []
        for pid, qty in requested.items():
            product = db.execute("SELECT * FROM produk WHERE id = ?", (pid,)).fetchone()
            if not product:
                raise ValueError("Produk tidak tersedia.")
            if product["stok"] < qty:
                raise ValueError(f"Stok {product['nama_produk']} tidak mencukupi (tersedia {product['stok']}).")
            verified.append((product, qty))

        subtotal_kotor = sum(product["harga"] * qty for product, qty in verified)
        if discount_type == "persen":
            if discount_value > 100:
                raise ValueError("Diskon persen tidak boleh lebih dari 100%.")
            diskon = (subtotal_kotor * discount_value) // 100
        else:
            if discount_value > subtotal_kotor:
                raise ValueError("Diskon nominal tidak boleh melebihi subtotal belanja.")
            diskon = discount_value

        total = subtotal_kotor - diskon
        if payment < total:
            raise ValueError("Uang pembayaran kurang dari total transaksi.")

        code = "TRX-" + datetime.now().strftime("%Y%m%d%H%M%S%f")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cursor = db.execute(
            """INSERT INTO transaksi
            (kode_transaksi, tanggal_transaksi, metode_pembayaran, subtotal_kotor, diskon, total_harga, jumlah_bayar, kembalian, status)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'SELESAI')""",
            (code, now_str, payment_method, subtotal_kotor, diskon, total, payment, payment - total),
        )
        transaction_id = cursor.lastrowid

        for product, qty in verified:
            # Simpan snapshot nama_produk dan harga_satuan ke detail_transaksi
            db.execute(
                """INSERT INTO detail_transaksi
                (transaksi_id, produk_id, nama_produk, harga_satuan, jumlah, subtotal)
                VALUES (?, ?, ?, ?, ?, ?)""",
                (transaction_id, product["id"], product["nama_produk"], product["harga"], qty, product["harga"] * qty),
            )
            # Update stok dengan syarat stok >= qty untuk menjamin konsistensi atomik
            updated = db.execute(
                "UPDATE produk SET stok = stok - ? WHERE id = ? AND stok >= ?",
                (qty, product["id"], qty),
            )
            if updated.rowcount != 1:
                raise ValueError("Stok berubah dan tidak mencukupi.")

            log_stock_movement(
                db,
                product["id"],
                product["kode_produk"],
                product["nama_produk"],
                "KELUAR",
                qty,
                product["stok"],
                product["stok"] - qty,
                referensi=code,
                keterangan=f"Penjualan kasir ({payment_method})",
            )

        # MATERI 11: COMMIT menyimpan header, detail, pengurangan stok, dan log stok secara atomik
        db.commit()
        flash("Transaksi berhasil disimpan.", "success")
        return redirect(url_for("transaksi_detail", transaction_id=transaction_id))
    except Exception as error:
        if db is not None:
            # MATERI 11: ROLLBACK membatalkan seluruh perubahan jika terjadi kesalahan
            db.rollback()
        flash("Transaksi gagal: " + str(error), "danger")
        return redirect(url_for("kasir"))
    finally:
        if db is not None:
            db.close()


def transaction_filters():
    code = request.args.get("kode", "").strip()
    start = request.args.get("mulai", "").strip()
    end = request.args.get("sampai", "").strip()
    method = request.args.get("metode", "").strip()
    status = request.args.get("status", "").strip()

    clauses, params = [], []
    if code:
        clauses.append("kode_transaksi LIKE ?")
        params.append(f"%{code}%")
    if start:
        clauses.append("date(tanggal_transaksi) >= ?")
        params.append(start)
    if end:
        clauses.append("date(tanggal_transaksi) <= ?")
        params.append(end)
    if method in ALLOWED_PAYMENT_METHODS:
        clauses.append("metode_pembayaran = ?")
        params.append(method)
    if status in ALLOWED_TX_STATUS:
        clauses.append("status = ?")
        params.append(status)
    return code, start, end, method, status, clauses, params


@app.route("/transaksi")
def transaksi():
    code, start, end, method, status, clauses, params = transaction_filters()
    where_sql = (" WHERE " + " AND ".join(clauses)) if clauses else ""
    sql = "SELECT * FROM transaksi" + where_sql + " ORDER BY tanggal_transaksi DESC, id DESC"

    db = get_db_connection()
    rows = db.execute(sql, params).fetchall()
    summary_sql = (
        "SELECT COUNT(CASE WHEN status = 'SELESAI' THEN 1 END) AS jumlah_selesai, "
        "COUNT(CASE WHEN status = 'DIBATALKAN' THEN 1 END) AS jumlah_batal, "
        "COALESCE(SUM(CASE WHEN status = 'SELESAI' THEN diskon ELSE 0 END), 0) AS total_diskon, "
        "COALESCE(SUM(CASE WHEN status = 'SELESAI' THEN total_harga ELSE 0 END), 0) AS total_omzet "
        "FROM transaksi" + where_sql
    )
    summary = db.execute(summary_sql, params).fetchone()
    db.close()
    return render_template(
        "transaksi.html",
        transactions=rows,
        summary=summary,
        code=code,
        start=start,
        end=end,
        method=method,
        status=status,
    )


@app.route("/transaksi/<int:transaction_id>")
def transaksi_detail(transaction_id):
    db = get_db_connection()
    transaction = db.execute("SELECT * FROM transaksi WHERE id = ?", (transaction_id,)).fetchone()
    details = db.execute(
        """SELECT d.*, p.kode_produk
        FROM detail_transaksi d
        INNER JOIN produk p ON p.id = d.produk_id
        WHERE d.transaksi_id = ?""",
        (transaction_id,),
    ).fetchall()
    db.close()
    if not transaction:
        flash("Transaksi tidak ditemukan.", "danger")
        return redirect(url_for("transaksi"))
    return render_template("transaksi_detail.html", transaction=transaction, details=details)


@app.post("/transaksi/<int:transaction_id>/batal")
def transaksi_batal(transaction_id):
    """PENGEMBANGAN #7: Pembatalan transaksi yang mengembalikan stok secara atomik."""
    alasan = request.form.get("alasan_batal", "").strip()
    if not alasan:
        flash("Alasan pembatalan wajib diisi.", "danger")
        return redirect(url_for("transaksi_detail", transaction_id=transaction_id))

    db = get_db_connection()
    try:
        db.execute("BEGIN IMMEDIATE")
        transaction = db.execute("SELECT * FROM transaksi WHERE id = ?", (transaction_id,)).fetchone()
        if not transaction:
            raise ValueError("Transaksi tidak ditemukan.")
        if transaction["status"] == "DIBATALKAN":
            raise ValueError("Transaksi ini sudah dibatalkan sebelumnya.")

        items = db.execute(
            "SELECT * FROM detail_transaksi WHERE transaksi_id = ?",
            (transaction_id,),
        ).fetchall()
        for item in items:
            product = db.execute(
                "SELECT id, kode_produk, nama_produk, stok FROM produk WHERE id = ?",
                (item["produk_id"],),
            ).fetchone()
            if not product:
                raise ValueError("Produk terkait tidak ditemukan di database.")
            old_stock = product["stok"]
            new_stock = old_stock + item["jumlah"]
            db.execute(
                "UPDATE produk SET stok = stok + ? WHERE id = ?",
                (item["jumlah"], product["id"]),
            )
            log_stock_movement(
                db,
                product["id"],
                product["kode_produk"],
                product["nama_produk"],
                "MASUK",
                item["jumlah"],
                old_stock,
                new_stock,
                referensi=transaction["kode_transaksi"],
                keterangan=f"Retur pembatalan transaksi: {alasan}",
            )

        db.execute(
            """UPDATE transaksi
            SET status = 'DIBATALKAN', alasan_batal = ?, dibatalkan_pada = ?
            WHERE id = ?""",
            (alasan, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), transaction_id),
        )
        db.commit()
        flash("Transaksi berhasil dibatalkan dan stok produk telah dikembalikan.", "success")
    except Exception as error:
        db.rollback()
        flash("Gagal membatalkan transaksi: " + str(error), "danger")
    finally:
        db.close()
    return redirect(url_for("transaksi_detail", transaction_id=transaction_id))


def make_excel(rows, details, product_recap):
    """Membuat workbook Excel 3 worksheet: Ringkasan, Detail, dan Rekap Produk."""
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Ringkasan Transaksi"
    detail_sheet = workbook.create_sheet("Detail Penjualan")
    recap_sheet = workbook.create_sheet("Rekap Produk")

    summary.append(
        ["Nomor", "Kode Transaksi", "Tanggal", "Metode", "Status", "Subtotal", "Diskon", "Total Harga", "Jumlah Bayar", "Kembalian"]
    )
    for number, row in enumerate(rows, 1):
        subtotal_kotor = row["subtotal_kotor"] if row["subtotal_kotor"] else row["total_harga"]
        summary.append(
            [
                number,
                row["kode_transaksi"],
                row["tanggal_transaksi"],
                row["metode_pembayaran"],
                row["status"],
                subtotal_kotor,
                row["diskon"],
                row["total_harga"],
                row["jumlah_bayar"],
                row["kembalian"],
            ]
        )

    detail_sheet.append(["Kode Transaksi", "Tanggal", "Status", "Nama Produk", "Harga Satuan", "Jumlah", "Subtotal"])
    for row in details:
        detail_sheet.append(list(row))

    # PENGEMBANGAN #5: Worksheet Rekap Produk
    recap_sheet.append(["Nomor", "Kode Produk", "Nama Produk", "Jumlah Transaksi", "Total Terjual", "Total Omzet"])
    for number, row in enumerate(product_recap, 1):
        recap_sheet.append(
            [
                number,
                row["kode_produk"],
                row["nama_produk"],
                row["jumlah_transaksi"],
                row["total_terjual"],
                row["total_omzet"],
            ]
        )

    header_fill = PatternFill("solid", fgColor="134E4A")
    thin = Side(style="thin", color="CBD5E1")

    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(vertical="center")
        for column in sheet.columns:
            max_len = max(len(str(c.value or "")) for c in column)
            sheet.column_dimensions[get_column_letter(column[0].column)].width = min(max(max_len + 3, 12), 32)
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.border = Border(bottom=thin)

    for row in summary.iter_rows(min_row=2, min_col=6, max_col=10):
        for cell in row:
            cell.number_format = '"Rp"#,##0'
    for row in detail_sheet.iter_rows(min_row=2, min_col=5, max_col=5):
        row[0].number_format = '"Rp"#,##0'
    for row in detail_sheet.iter_rows(min_row=2, min_col=7, max_col=7):
        row[0].number_format = '"Rp"#,##0'
    for row in recap_sheet.iter_rows(min_row=2, min_col=6, max_col=6):
        row[0].number_format = '"Rp"#,##0'

    if summary.max_row >= 2:
        last_summary_row = summary.max_row
        total_row = last_summary_row + 2
        summary.cell(total_row, 7, "Total Pendapatan (Selesai)").font = Font(bold=True)
        total_cell = summary.cell(
            total_row,
            8,
            f'=SUMIF(E2:E{last_summary_row},"SELESAI",H2:H{last_summary_row})',
        )
        total_cell.font = Font(bold=True)
        total_cell.number_format = '"Rp"#,##0'

    if recap_sheet.max_row >= 2:
        last_recap_row = recap_sheet.max_row
        recap_total_row = last_recap_row + 2
        recap_sheet.cell(recap_total_row, 4, "Total Keseluruhan").font = Font(bold=True)
        qty_cell = recap_sheet.cell(recap_total_row, 5, f"=SUM(E2:E{last_recap_row})")
        qty_cell.font = Font(bold=True)
        omzet_cell = recap_sheet.cell(recap_total_row, 6, f"=SUM(F2:F{last_recap_row})")
        omzet_cell.font = Font(bold=True)
        omzet_cell.number_format = '"Rp"#,##0'

    filename = "laporan_penjualan_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".xlsx"
    path = EXPORT_DIR / filename
    workbook.save(path)
    return filename


@app.route("/transaksi/export")
def export_excel():
    code, start, end, method, status, clauses, params = transaction_filters()
    where_sql = (" WHERE " + " AND ".join(clauses)) if clauses else ""
    sql = "SELECT * FROM transaksi" + where_sql + " ORDER BY tanggal_transaksi DESC, id DESC"

    db = get_db_connection()
    rows = db.execute(sql, params).fetchall()
    ids = [row["id"] for row in rows]
    details = []
    product_recap = []
    if ids:
        placeholders = ",".join("?" * len(ids))
        details = db.execute(
            f"""SELECT t.kode_transaksi, t.tanggal_transaksi, t.status, d.nama_produk, d.harga_satuan, d.jumlah, d.subtotal
            FROM detail_transaksi d
            INNER JOIN transaksi t ON t.id = d.transaksi_id
            WHERE t.id IN ({placeholders})
            ORDER BY t.tanggal_transaksi DESC, d.id ASC""",
            ids,
        ).fetchall()

        # Rekap penjualan per produk hanya menghitung transaksi SELESAI dalam filter
        product_recap = db.execute(
            f"""SELECT COALESCE(p.kode_produk, '-') AS kode_produk,
                   d.nama_produk,
                   COUNT(DISTINCT t.id) AS jumlah_transaksi,
                   SUM(d.jumlah) AS total_terjual,
                   SUM(d.subtotal) AS total_omzet
            FROM detail_transaksi d
            INNER JOIN transaksi t ON t.id = d.transaksi_id
            LEFT JOIN produk p ON p.id = d.produk_id
            WHERE t.id IN ({placeholders}) AND t.status = 'SELESAI'
            GROUP BY d.produk_id, d.nama_produk
            ORDER BY total_terjual DESC, total_omzet DESC""",
            ids,
        ).fetchall()
    db.close()

    filename = make_excel(rows, details, product_recap)
    return send_from_directory(EXPORT_DIR, filename, as_attachment=True)


@app.route("/stok")
def stok():
    """PENGEMBANGAN #8: Halaman laporan stok masuk dan stok keluar."""
    tipe = request.args.get("tipe", "").strip()
    keyword = request.args.get("q", "").strip()
    start = request.args.get("mulai", "").strip()
    end = request.args.get("sampai", "").strip()

    clauses, params = [], []
    if tipe in {"MASUK", "KELUAR"}:
        clauses.append("r.tipe = ?")
        params.append(tipe)
    if keyword:
        clauses.append("(r.kode_produk LIKE ? OR r.nama_produk LIKE ? OR r.referensi LIKE ? OR r.keterangan LIKE ?)")
        like_term = f"%{keyword}%"
        params.extend([like_term, like_term, like_term, like_term])
    if start:
        clauses.append("date(r.created_at) >= ?")
        params.append(start)
    if end:
        clauses.append("date(r.created_at) <= ?")
        params.append(end)

    where_sql = (" WHERE " + " AND ".join(clauses)) if clauses else ""
    db = get_db_connection()
    movements = db.execute(
        f"""SELECT r.*
        FROM riwayat_stok r
        {where_sql}
        ORDER BY r.created_at DESC, r.id DESC
        LIMIT 200""",
        params,
    ).fetchall()

    summary = db.execute(
        f"""SELECT
            COALESCE(SUM(CASE WHEN r.tipe = 'MASUK' THEN r.jumlah ELSE 0 END), 0) AS total_masuk,
            COALESCE(SUM(CASE WHEN r.tipe = 'KELUAR' THEN r.jumlah ELSE 0 END), 0) AS total_keluar
        FROM riwayat_stok r
        {where_sql}""",
        params,
    ).fetchone()

    products = db.execute("SELECT id, kode_produk, nama_produk, stok FROM produk ORDER BY nama_produk ASC").fetchall()
    db.close()
    return render_template(
        "stok.html",
        movements=movements,
        summary=summary,
        products=products,
        tipe=tipe,
        q=keyword,
        start=start,
        end=end,
    )


@app.post("/stok/sesuaikan")
def stok_sesuaikan():
    """Menambah stok masuk (restok) atau mencatat stok keluar (rusak/koreksi) secara atomik."""
    db = None
    try:
        product_id = read_int(request.form, "produk_id", "Produk", 1)
        tipe = request.form.get("tipe", "").strip()
        if tipe not in {"MASUK", "KELUAR"}:
            raise ValueError("Tipe mutasi stok harus MASUK atau KELUAR.")
        jumlah = read_int(request.form, "jumlah", "Jumlah", 1)
        keterangan = request.form.get("keterangan", "").strip() or (
            "Restok barang masuk" if tipe == "MASUK" else "Pengurangan stok manual"
        )

        db = get_db_connection()
        db.execute("BEGIN IMMEDIATE")
        product = db.execute("SELECT * FROM produk WHERE id = ?", (product_id,)).fetchone()
        if not product:
            raise ValueError("Produk tidak ditemukan.")

        old_stock = product["stok"]
        if tipe == "KELUAR" and old_stock < jumlah:
            raise ValueError(f"Stok {product['nama_produk']} hanya {old_stock}, tidak cukup dikurangi {jumlah}.")

        new_stock = old_stock + jumlah if tipe == "MASUK" else old_stock - jumlah
        db.execute("UPDATE produk SET stok = ? WHERE id = ?", (new_stock, product_id))
        referensi = "RESTOK-" + datetime.now().strftime("%Y%m%d%H%M%S")
        log_stock_movement(
            db,
            product_id,
            product["kode_produk"],
            product["nama_produk"],
            tipe,
            jumlah,
            old_stock,
            new_stock,
            referensi=referensi,
            keterangan=keterangan,
        )
        db.commit()
        flash(f"Mutasi stok {tipe} untuk {product['nama_produk']} berhasil dicatat.", "success")
    except Exception as error:
        if db is not None:
            db.rollback()
        flash("Gagal mencatat mutasi stok: " + str(error), "danger")
    finally:
        if db is not None:
            db.close()
    return redirect(url_for("stok"))


@app.route("/pengaturan", methods=["GET", "POST"])
def pengaturan():
    """PENGEMBANGAN #9: Halaman profil toko dan pengaturan aplikasi."""
    if request.method == "POST":
        nama_toko = request.form.get("nama_toko", "").strip()
        tagline = request.form.get("tagline", "").strip()
        alamat = request.form.get("alamat", "").strip()
        telepon = request.form.get("telepon", "").strip()
        pesan_struk = request.form.get("pesan_struk", "").strip()

        try:
            batas_stok_rendah = read_int(request.form, "batas_stok_rendah", "Batas stok rendah", 0, 1000)
            if not nama_toko or len(nama_toko) > 80:
                raise ValueError("Nama toko wajib diisi (maksimal 80 karakter).")
            if not alamat or len(alamat) > 200:
                raise ValueError("Alamat toko wajib diisi (maksimal 200 karakter).")

            db = get_db_connection()
            db.execute(
                """INSERT INTO pengaturan_toko (id, nama_toko, tagline, alamat, telepon, pesan_struk, batas_stok_rendah)
                VALUES (1, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(id) DO UPDATE SET
                    nama_toko = excluded.nama_toko,
                    tagline = excluded.tagline,
                    alamat = excluded.alamat,
                    telepon = excluded.telepon,
                    pesan_struk = excluded.pesan_struk,
                    batas_stok_rendah = excluded.batas_stok_rendah""",
                (nama_toko, tagline, alamat, telepon, pesan_struk, batas_stok_rendah),
            )
            db.commit()
            db.close()
            flash("Pengaturan dan profil toko berhasil disimpan.", "success")
            return redirect(url_for("pengaturan"))
        except ValueError as error:
            flash("Gagal menyimpan pengaturan: " + str(error), "danger")

    settings = get_store_settings()
    return render_template("pengaturan.html", settings=settings)


@app.route("/backup")
def backup():
    files = sorted(
        [p for p in BACKUP_DIR.iterdir() if p.is_file() and p.suffix == ".db"],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    return render_template("backup.html", files=files)


@app.post("/backup/create")
def backup_create():
    filename = "smartpos_backup_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".db"
    target = BACKUP_DIR / filename
    source = get_db_connection()
    destination = sqlite3.connect(target)
    try:
        # MATERI 12: sqlite3.Connection.backup() menjamin salinan database konsisten
        source.backup(destination)
        flash("Backup database berhasil dibuat.", "success")
    finally:
        destination.close()
        source.close()
    return redirect(url_for("backup"))


@app.get("/backup/download/<path:filename>")
def backup_download(filename):
    if Path(filename).name != filename or not filename.endswith(".db"):
        return "Nama file tidak valid", 400
    return send_from_directory(BACKUP_DIR, filename, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True, host="127.0.0.1", port=5000)
