import sqlite3
from pathlib import Path
from database import DATABASE_PATH

db_path = Path(DATABASE_PATH)
print("Target DB:", db_path)

conn = sqlite3.connect(db_path)
cols = [row[1] for row in conn.execute("PRAGMA table_info(transaksi)").fetchall()]

if "metode_pembayaran" not in cols:
    conn.execute("ALTER TABLE transaksi ADD COLUMN metode_pembayaran TEXT NOT NULL DEFAULT 'Tunai'")
    conn.commit()
    print("Kolom metode_pembayaran berhasil ditambahkan!")
else:
    print("Kolom metode_pembayaran sudah ada.")

conn.close()