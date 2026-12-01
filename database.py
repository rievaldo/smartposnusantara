"""Fungsi koneksi database SQLite untuk SmartPOS."""
import sqlite3
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DATABASE_DIR = BASE_DIR / "database"
DATABASE_PATH = DATABASE_DIR / "smartpos.db"


def get_db_connection(db_path=None):
    """Membuka koneksi SQLite dengan Row factory dan foreign_keys aktif."""
    target = Path(db_path) if db_path else DATABASE_PATH
    target.parent.mkdir(parents=True, exist_ok=True)
    # MATERI 1: Koneksi database SQLite menggunakan modul bawaan sqlite3
    connection = sqlite3.connect(target)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection
