"""Membuat schema, migrasi kolom aman, dan mengisi data awal tanpa duplikasi."""
import sqlite3
from pathlib import Path
from database import DATABASE_PATH, DATABASE_DIR

CATEGORIES = ["Makanan", "Minuman", "Alat Tulis", "Elektronik", "Kebutuhan Harian"]
PRODUCTS = [
    ("PRD001", "Kopi Susu", "Kopi Nusantara", "Minuman", 15000, 30),
    ("PRD002", "Americano", "Kopi Nusantara", "Minuman", 12000, 25),
    ("PRD003", "Air Mineral", "Sumber Segar", "Minuman", 5000, 50),
    ("PRD004", "Roti Cokelat", "Sari Bakery", "Makanan", 8000, 20),
    ("PRD005", "Pulpen", "Standard Stationery", "Alat Tulis", 3000, 100),
    ("PRD006", "Buku Tulis", "Sinar Dunia", "Alat Tulis", 7000, 60),
    ("PRD007", "Pensil 2B", "Faber Prima", "Alat Tulis", 2500, 80),
    ("PRD008", "Penghapus", "Faber Prima", "Alat Tulis", 2000, 70),
    ("PRD009", "Keyboard USB", "LogiTech Indo", "Elektronik", 85000, 12),
    ("PRD010", "Mouse Wireless", "LogiTech Indo", "Elektronik", 120000, 8),
    ("PRD011", "Flashdisk 32GB", "SanDisk Distro", "Elektronik", 75000, 15),
    ("PRD012", "Mi Instan", "Indofood Makmur", "Kebutuhan Harian", 3500, 45),
    ("PRD013", "Tisu Wajah", "Paseo Niaga", "Kebutuhan Harian", 11000, 18),
    ("PRD014", "Sabun Mandi", "Unilever Distro", "Kebutuhan Harian", 6000, 35),
    ("PRD015", "Keripik Kentang", "Snack Sejahtera", "Makanan", 10000, 5),
]


def _ensure_column(connection, table, column, definition):
    """Menambahkan kolom pada tabel lama apabila belum tersedia."""
    existing = {row[1] for row in connection.execute(f"PRAGMA table_info({table})").fetchall()}
    if column not in existing:
        connection.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


def initialize_database(db_path=None):
    """Inisialisasi schema, migrasi kolom tambahan, dan seed data idempoten."""
    target = Path(db_path) if db_path else DATABASE_PATH
    target.parent.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(target)
    connection.execute("PRAGMA foreign_keys = ON")

    # Migrasi tabel lama sebelum executescript agar indeks pada kolom baru tidak gagal
    existing_tables = {
        row[0]
        for row in connection.execute(
            "SELECT name FROM sqlite_master WHERE type='table'"
        ).fetchall()
    }
    if "produk" in existing_tables:
        _ensure_column(connection, "produk", "supplier", "TEXT NOT NULL DEFAULT '-'")
    if "transaksi" in existing_tables:
        _ensure_column(connection, "transaksi", "metode_pembayaran", "TEXT NOT NULL DEFAULT 'Tunai'")
        _ensure_column(connection, "transaksi", "subtotal_kotor", "INTEGER NOT NULL DEFAULT 0")
        _ensure_column(connection, "transaksi", "diskon", "INTEGER NOT NULL DEFAULT 0")
        _ensure_column(connection, "transaksi", "status", "TEXT NOT NULL DEFAULT 'SELESAI'")
        _ensure_column(connection, "transaksi", "alasan_batal", "TEXT NOT NULL DEFAULT ''")
        _ensure_column(connection, "transaksi", "dibatalkan_pada", "TEXT DEFAULT NULL")
        connection.execute(
            "UPDATE transaksi SET subtotal_kotor = total_harga WHERE subtotal_kotor = 0 AND total_harga > 0"
        )

    schema = Path(__file__).with_name("schema.sql").read_text(encoding="utf-8")
    # MATERI 3: Eksekusi DDL schema dan pembuatan indeks
    connection.executescript(schema)

    # Seed kategori tanpa duplikasi menggunakan INSERT OR IGNORE
    for category in CATEGORIES:
        connection.execute(
            "INSERT OR IGNORE INTO kategori (nama_kategori) VALUES (?)",
            (category,),
        )

    # Seed produk awal tanpa duplikasi berdasarkan kode_produk UNIQUE
    for code, name, supplier, category, price, stock in PRODUCTS:
        cursor = connection.execute(
            """INSERT OR IGNORE INTO produk
            (kode_produk, nama_produk, supplier, kategori_id, harga, stok)
            VALUES (?, ?, ?, (SELECT id FROM kategori WHERE nama_kategori = ?), ?, ?)""",
            (code, name, supplier, category, price, stock),
        )
        # Lengkapi supplier untuk data lama yang masih '-'
        connection.execute(
            "UPDATE produk SET supplier = ? WHERE kode_produk = ? AND (supplier = '-' OR supplier = '')",
            (supplier, code),
        )
        # Catat stok awal ke riwayat_stok hanya saat baris produk baru dibuat
        if cursor.rowcount == 1 and stock > 0:
            product_id = cursor.lastrowid
            connection.execute(
                """INSERT INTO riwayat_stok
                (produk_id, kode_produk, nama_produk, tipe, jumlah, stok_sebelum, stok_sesudah, referensi, keterangan)
                VALUES (?, ?, ?, 'MASUK', ?, 0, ?, 'SEED-AWAL', 'Stok awal produk')""",
                (product_id, code, name, stock, stock),
            )

    # Seed profil toko default (single row id = 1)
    connection.execute(
        """INSERT OR IGNORE INTO pengaturan_toko
        (id, nama_toko, tagline, alamat, telepon, pesan_struk, batas_stok_rendah)
        VALUES (1, ?, ?, ?, ?, ?, ?)""",
        (
            "SmartPOS Nusantara",
            "Point of Sale Cepat & Akurat",
            "Jl. Merdeka No. 10, Bandung",
            "0812-3456-7890",
            "Terima kasih telah berbelanja di toko kami!",
            5,
        ),
    )

    # commit() menyimpan seluruh perubahan secara permanen.
    connection.commit()
    connection.close()
    print(f"Database siap: {target}")


if __name__ == "__main__":
    initialize_database()
