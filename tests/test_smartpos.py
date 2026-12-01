"""Pengujian otomatis seluruh skenario wajib dan fitur pengembangan SmartPOS."""
import sqlite3
import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook

import app as smartpos_app
import database
import init_db


class SmartPOSTestCase(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self.tmpdir.name)
        self.db_path = self.tmp_path / "test_smartpos.db"
        self.export_dir = self.tmp_path / "exports"
        self.backup_dir = self.tmp_path / "backups"
        self.export_dir.mkdir(parents=True, exist_ok=True)
        self.backup_dir.mkdir(parents=True, exist_ok=True)

        self.orig_db_path = database.DATABASE_PATH
        self.orig_app_db_path = smartpos_app.DATABASE_PATH
        self.orig_export_dir = smartpos_app.EXPORT_DIR
        self.orig_backup_dir = smartpos_app.BACKUP_DIR

        database.DATABASE_PATH = self.db_path
        smartpos_app.DATABASE_PATH = self.db_path
        smartpos_app.EXPORT_DIR = self.export_dir
        smartpos_app.BACKUP_DIR = self.backup_dir

        init_db.initialize_database(self.db_path)
        smartpos_app.app.config["TESTING"] = True
        self.client = smartpos_app.app.test_client()

    def tearDown(self):
        database.DATABASE_PATH = self.orig_db_path
        smartpos_app.DATABASE_PATH = self.orig_app_db_path
        smartpos_app.EXPORT_DIR = self.orig_export_dir
        smartpos_app.BACKUP_DIR = self.orig_backup_dir
        self.tmpdir.cleanup()

    def _get_conn(self):
        return database.get_db_connection(self.db_path)

    def test_01_database_dibuat_dari_awal_dan_seed_idempoten(self):
        """Skenario 1 & 2: Database dibuat dari awal dan seed berulang tanpa duplikasi."""
        init_db.initialize_database(self.db_path)
        init_db.initialize_database(self.db_path)
        conn = self._get_conn()
        kategori_count = conn.execute("SELECT COUNT(*) FROM kategori").fetchone()[0]
        produk_count = conn.execute("SELECT COUNT(*) FROM produk").fetchone()[0]
        toko_count = conn.execute("SELECT COUNT(*) FROM pengaturan_toko").fetchone()[0]
        conn.close()
        self.assertEqual(kategori_count, len(init_db.CATEGORIES))
        self.assertEqual(produk_count, len(init_db.PRODUCTS))
        self.assertEqual(toko_count, 1)

    def test_02_produk_crud_dan_kode_duplikat_ditolak(self):
        """Skenario 3 & 4: Tambah, tampil, ubah, hapus produk serta tolak kode duplikat."""
        conn = self._get_conn()
        cat_id = conn.execute("SELECT id FROM kategori LIMIT 1").fetchone()["id"]
        conn.close()

        # Tambah produk
        resp = self.client.post(
            "/produk/tambah",
            data={
                "kode_produk": "PRD999",
                "nama_produk": "Teh Botol Test",
                "supplier": "PT Sosro",
                "kategori_id": str(cat_id),
                "harga": "6500",
                "stok": "12",
            },
            follow_redirects=True,
        )
        self.assertEqual(resp.status_code, 200)
        self.assertIn(b"Teh Botol Test", resp.data)
        self.assertIn(b"PT Sosro", resp.data)

        # Kode duplikat ditolak
        dup = self.client.post(
            "/produk/tambah",
            data={
                "kode_produk": "PRD999",
                "nama_produk": "Produk Duplikat",
                "supplier": "PT Lain",
                "kategori_id": str(cat_id),
                "harga": "5000",
                "stok": "5",
            },
            follow_redirects=True,
        )
        self.assertIn(b"Kode produk sudah digunakan", dup.data)

        conn = self._get_conn()
        prod = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD999'").fetchone()
        conn.close()
        self.assertIsNotNone(prod)

        # Ubah produk
        edit_resp = self.client.post(
            f"/produk/edit/{prod['id']}",
            data={
                "nama_produk": "Teh Botol Edited",
                "supplier": "PT Sosro Baru",
                "kategori_id": str(cat_id),
                "harga": "7000",
                "stok": "15",
            },
            follow_redirects=True,
        )
        self.assertIn(b"Teh Botol Edited", edit_resp.data)

        # Hapus produk yang belum punya transaksi
        del_resp = self.client.post(f"/produk/hapus/{prod['id']}", follow_redirects=True)
        self.assertIn(b"Produk berhasil dihapus", del_resp.data)

    def test_03_pencarian_dan_filter_rentang_harga(self):
        """Skenario 5 & Pengembangan #1: Pencarian kata kunci, supplier, dan rentang harga."""
        resp = self.client.get("/produk?q=Kopi&harga_min=10000&harga_max=15000")
        self.assertEqual(resp.status_code, 200)
        self.assertIn(b"Kopi Susu", resp.data)
        self.assertNotIn(b"Mouse Wireless", resp.data)

        resp_range = self.client.get("/produk?harga_min=80000&harga_max=150000")
        self.assertIn(b"Keyboard USB", resp_range.data)
        self.assertIn(b"Mouse Wireless", resp_range.data)
        self.assertNotIn(b"Air Mineral", resp_range.data)

    def test_04_checkout_multiproduk_diskon_stok_dan_snapshot(self):
        """Skenario 6, 7, 11 & Pengembangan #4: Multi produk, stok berkurang, diskon, snapshot."""
        conn = self._get_conn()
        p1 = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD001'").fetchone()  # 15000, stok 30
        p2 = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD003'").fetchone()  # 5000, stok 50
        conn.close()

        # Beli 2 PRD001 (30000) + 3 PRD003 (15000) = 45000, diskon 5000 => 40000, bayar 50000
        resp = self.client.post(
            "/kasir/checkout",
            data={
                "items": f"{p1['id']}:2,{p2['id']}:3",
                "metode_pembayaran": "Tunai",
                "diskon_tipe": "nominal",
                "diskon_nilai": "5000",
                "jumlah_bayar": "50000",
            },
            follow_redirects=True,
        )
        self.assertEqual(resp.status_code, 200)
        self.assertIn(b"Transaksi berhasil disimpan", resp.data)

        conn = self._get_conn()
        trx = conn.execute("SELECT * FROM transaksi ORDER BY id DESC LIMIT 1").fetchone()
        p1_after = conn.execute("SELECT stok FROM produk WHERE id = ?", (p1["id"],)).fetchone()["stok"]
        p2_after = conn.execute("SELECT stok FROM produk WHERE id = ?", (p2["id"],)).fetchone()["stok"]
        conn.close()

        self.assertEqual(trx["subtotal_kotor"], 45000)
        self.assertEqual(trx["diskon"], 5000)
        self.assertEqual(trx["total_harga"], 40000)
        self.assertEqual(trx["kembalian"], 10000)
        self.assertEqual(p1_after, 28)
        self.assertEqual(p2_after, 47)

        # Ubah nama & harga produk PRD001; detail transaksi lama harus tetap menyimpan snapshot lama
        self.client.post(
            f"/produk/edit/{p1['id']}",
            data={
                "nama_produk": "Kopi Susu Premium",
                "supplier": "Kopi Nusantara",
                "kategori_id": str(p1["kategori_id"]),
                "harga": "25000",
                "stok": "28",
            },
        )
        detail_resp = self.client.get(f"/transaksi/{trx['id']}")
        self.assertIn(b"Kopi Susu", detail_resp.data)
        self.assertNotIn(b"Kopi Susu Premium", detail_resp.data)
        self.assertIn(b"Rp15.000", detail_resp.data)

    def test_05_validasi_stok_kurang_bayar_kurang_diskon_dan_rollback(self):
        """Skenario 8, 9, 10: Stok kurang, pembayaran kurang, diskon invalid, rollback atomik."""
        conn = self._get_conn()
        p_low = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD015'").fetchone()  # stok 5, harga 10000
        p_ok = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD001'").fetchone()   # stok 30, harga 15000
        conn.close()

        # 1) Stok tidak cukup (PRD001 ok=2, tapi PRD015 minta 99 -> seluruh transaksi harus rollback!)
        resp_stock = self.client.post(
            "/kasir/checkout",
            data={
                "items": f"{p_ok['id']}:2,{p_low['id']}:99",
                "metode_pembayaran": "Tunai",
                "diskon_tipe": "nominal",
                "diskon_nilai": "0",
                "jumlah_bayar": "2000000",
            },
            follow_redirects=True,
        )
        self.assertIn(b"tidak mencukupi", resp_stock.data)

        # 2) Pembayaran kurang
        resp_pay = self.client.post(
            "/kasir/checkout",
            data={
                "items": f"{p_ok['id']}:2",
                "metode_pembayaran": "Tunai",
                "diskon_tipe": "nominal",
                "diskon_nilai": "0",
                "jumlah_bayar": "10000",
            },
            follow_redirects=True,
        )
        self.assertIn(b"Uang pembayaran kurang", resp_pay.data)

        # 3) Diskon melebihi subtotal ditolak backend
        resp_disc = self.client.post(
            "/kasir/checkout",
            data={
                "items": f"{p_ok['id']}:1",
                "metode_pembayaran": "Tunai",
                "diskon_tipe": "nominal",
                "diskon_nilai": "50000",
                "jumlah_bayar": "50000",
            },
            follow_redirects=True,
        )
        self.assertIn(b"Diskon nominal tidak boleh melebihi subtotal", resp_disc.data)

        # Pastikan tidak ada transaksi tercatat & stok p_ok tetap 30 (rollback bersih)
        conn = self._get_conn()
        trx_count = conn.execute("SELECT COUNT(*) FROM transaksi").fetchone()[0]
        p_ok_stock = conn.execute("SELECT stok FROM produk WHERE id = ?", (p_ok["id"],)).fetchone()["stok"]
        conn.close()
        self.assertEqual(trx_count, 0)
        self.assertEqual(p_ok_stock, 30)

    def test_06_pembatalan_transaksi_dan_mutasi_stok(self):
        """Pengembangan #7 & #8: Pembatalan transaksi mengembalikan stok & catat mutasi stok."""
        conn = self._get_conn()
        p1 = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD002'").fetchone()  # stok 25
        conn.close()

        self.client.post(
            "/kasir/checkout",
            data={
                "items": f"{p1['id']}:4",
                "metode_pembayaran": "QRIS",
                "diskon_tipe": "persen",
                "diskon_nilai": "10",
                "jumlah_bayar": "43200",
            },
        )
        conn = self._get_conn()
        trx = conn.execute("SELECT * FROM transaksi ORDER BY id DESC LIMIT 1").fetchone()
        stok_after_buy = conn.execute("SELECT stok FROM produk WHERE id = ?", (p1["id"],)).fetchone()["stok"]
        conn.close()
        self.assertEqual(stok_after_buy, 21)
        self.assertEqual(trx["total_harga"], 43200)

        # Batalkan transaksi
        cancel_resp = self.client.post(
            f"/transaksi/{trx['id']}/batal",
            data={"alasan_batal": "Pembeli batal"},
            follow_redirects=True,
        )
        self.assertIn(b"Transaksi berhasil dibatalkan", cancel_resp.data)

        conn = self._get_conn()
        trx_after = conn.execute("SELECT * FROM transaksi WHERE id = ?", (trx["id"],)).fetchone()
        stok_restored = conn.execute("SELECT stok FROM produk WHERE id = ?", (p1["id"],)).fetchone()["stok"]
        retur_log = conn.execute(
            "SELECT * FROM riwayat_stok WHERE referensi = ? AND tipe = 'MASUK'",
            (trx["kode_transaksi"],),
        ).fetchone()
        conn.close()

        self.assertEqual(trx_after["status"], "DIBATALKAN")
        self.assertEqual(stok_restored, 25)
        self.assertIsNotNone(retur_log)
        self.assertEqual(retur_log["jumlah"], 4)

        # Pembatalan ulang harus ditolak
        re_cancel = self.client.post(
            f"/transaksi/{trx['id']}/batal",
            data={"alasan_batal": "Coba ulang"},
            follow_redirects=True,
        )
        self.assertIn(b"sudah dibatalkan sebelumnya", re_cancel.data)

        # Penyesuaian stok manual MASUK dan penolakan KELUAR berlebih
        self.client.post(
            "/stok/sesuaikan",
            data={"produk_id": str(p1["id"]), "tipe": "MASUK", "jumlah": "5", "keterangan": "Restok harian"},
        )
        err_keluar = self.client.post(
            "/stok/sesuaikan",
            data={"produk_id": str(p1["id"]), "tipe": "KELUAR", "jumlah": "999", "keterangan": "Tes berlebih"},
            follow_redirects=True,
        )
        self.assertIn(b"tidak cukup dikurangi", err_keluar.data)

    def test_07_export_excel_tiga_worksheet(self):
        """Skenario 12 & Pengembangan #5: Export Excel dapat dibuka dan berisi Rekap Produk."""
        conn = self._get_conn()
        p1 = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD001'").fetchone()
        conn.close()
        self.client.post(
            "/kasir/checkout",
            data={
                "items": f"{p1['id']}:3",
                "metode_pembayaran": "Debit",
                "diskon_tipe": "nominal",
                "diskon_nilai": "0",
                "jumlah_bayar": "45000",
            },
        )

        resp = self.client.get("/transaksi/export")
        self.assertEqual(resp.status_code, 200)
        resp.close()
        exported_files = list(self.export_dir.glob("*.xlsx"))
        self.assertEqual(len(exported_files), 1)

        wb = load_workbook(exported_files[0])
        self.assertEqual(wb.sheetnames, ["Ringkasan Transaksi", "Detail Penjualan", "Rekap Produk"])
        recap = wb["Rekap Produk"]
        self.assertEqual(recap.cell(2, 3).value, "Kopi Susu")
        self.assertEqual(recap.cell(2, 5).value, 3)

    def test_08_backup_database_dibuat_dan_diunduh(self):
        """Skenario 13: Backup database dapat dibuat via Connection.backup() dan diunduh."""
        create_resp = self.client.post("/backup/create", follow_redirects=True)
        self.assertEqual(create_resp.status_code, 200)
        self.assertIn(b"Backup database berhasil dibuat", create_resp.data)

        backups = list(self.backup_dir.glob("*.db"))
        self.assertEqual(len(backups), 1)
        backup_file = backups[0]

        dl_resp = self.client.get(f"/backup/download/{backup_file.name}")
        self.assertEqual(dl_resp.status_code, 200)
        data = dl_resp.data
        dl_resp.close()
        self.assertTrue(data.startswith(b"SQLite format 3"))

        # Verifikasi file backup valid dibuka SQLite
        bconn = sqlite3.connect(backup_file)
        count = bconn.execute("SELECT COUNT(*) FROM produk").fetchone()[0]
        bconn.close()
        self.assertEqual(count, len(init_db.PRODUCTS))

    def test_09_semua_menu_utama_dan_pengaturan_berfungsi(self):
        """Skenario 14 & Pengembangan #9: Semua menu utama dapat diakses tanpa error."""
        # Update profil toko
        save_cfg = self.client.post(
            "/pengaturan",
            data={
                "nama_toko": "Toko Praktikum Jaya",
                "tagline": "Cepat dan Rapi",
                "alamat": "Jl. Kampus No. 1",
                "telepon": "0811223344",
                "pesan_struk": "Sampai jumpa lagi!",
                "batas_stok_rendah": "5",
            },
            follow_redirects=True,
        )
        self.assertIn(b"Pengaturan dan profil toko berhasil disimpan", save_cfg.data)

        routes = ["/", "/kasir", "/produk", "/produk/tambah", "/kategori", "/transaksi", "/stok", "/backup", "/pengaturan"]
        for route in routes:
            resp = self.client.get(route)
            self.assertEqual(resp.status_code, 200, f"Route {route} gagal dengan status {resp.status_code}")
            self.assertIn(b"Toko Praktikum Jaya", resp.data)

    def test_10_dashboard_terlaris_pendapatan_dan_hapus_produk_terpakai_ditolak(self):
        """Pengembangan #2, #3 & integritas FK: Top 5 terlaris, ringkasan tanggal, cegah hapus produk bertransaksi."""
        conn = self._get_conn()
        p1 = conn.execute("SELECT * FROM produk WHERE kode_produk = 'PRD001'").fetchone()
        conn.close()

        self.client.post(
            "/kasir/checkout",
            data={
                "items": f"{p1['id']}:5",
                "metode_pembayaran": "Tunai",
                "diskon_tipe": "nominal",
                "diskon_nilai": "0",
                "jumlah_bayar": "100000",
            },
        )

        dash = self.client.get("/")
        self.assertEqual(dash.status_code, 200)
        self.assertIn(b"Lima Produk Terlaris", dash.data)
        self.assertIn(b"5 pcs", dash.data)
        self.assertIn(b"Ringkasan Pendapatan per Tanggal", dash.data)

        del_used = self.client.post(f"/produk/hapus/{p1['id']}", follow_redirects=True)
        self.assertIn(b"memiliki riwayat transaksi", del_used.data)


if __name__ == "__main__":
    unittest.main(verbosity=2)
