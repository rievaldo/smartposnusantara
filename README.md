# SmartPOS Nusantara — Pengembangan Aplikasi Kasir (Flask & SQLite)

**Mata Kuliah:** Automation System  
**Materi:** Flask, SQLite (`sqlite3`), CRUD, `JOIN`, Transaksi Database, OpenPyXL, Backup SQLite  
**Nama Aplikasi:** SmartPOS Nusantara  
**Anggota Kelompok:**
- `[Nama Mahasiswa 1]` — `[NIM]`
- `[Nama Mahasiswa 2]` — `[NIM]`
- *(Sesuaikan dengan data anggota kelompok Anda)*

---

## 1. Deskripsi & Fitur yang Ditambahkan

Aplikasi ini dikembangkan dari project awal `smartpos/` menggunakan **Python, Flask, SQLite (`sqlite3` tanpa ORM), Jinja2, Bootstrap 5, JavaScript Vanilla, dan OpenPyXL**. Seluruh antarmuka menggunakan Bahasa Indonesia dan harga disimpan dalam `INTEGER` Rupiah.

Pengembangan nyata yang ditambahkan (melampaui minimal 3 poin pada panduan tugas):

1. **Filter Produk Berdasarkan Rentang Harga & Supplier** (`/produk`):
   - Mendukung filter `harga_min` dan `harga_max` secara parameterized (`p.harga >= ?` dan `p.harga <= ?`), filter kategori, filter supplier, pencarian `LIKE` (kode, nama, supplier), filter stok rendah, serta pengurutan.
2. **Lima Produk Terlaris** (`/`):
   - Ditampilkan di Dashboard menggunakan query `SUM(d.jumlah)`, `SUM(d.subtotal)`, `GROUP BY`, `ORDER BY`, dan `LIMIT 5` untuk transaksi berstatus `'SELESAI'`.
3. **Ringkasan & Grafik Pendapatan Harian** (`/`):
   - Menampilkan ringkasan transaksi dan grafik batang CSS/HTML pendapatan per tanggal untuk 7 hari aktif terakhir menggunakan `GROUP BY date(tanggal_transaksi)`.
4. **Diskon Transaksi dengan Validasi Backend** (`/kasir/checkout`):
   - Mendukung diskon **Nominal (Rp)** maupun **Persen (%)** dengan validasi ketat di backend (`0 <= diskon <= subtotal_kotor`, persen `0..100`) serta validasi pembayaran setelah diskon.
5. **Worksheet `Rekap Produk` pada Export Excel** (`/transaksi/export`):
   - File `.xlsx` kini menghasilkan 3 worksheet: `Ringkasan Transaksi`, `Detail Penjualan`, dan `Rekap Produk` (menggunakan `SUM(d.jumlah)`, `SUM(d.subtotal)`, `GROUP BY`, serta formula `SUMIF`/`SUM`).
6. **Field `supplier` / Merek pada Tabel Produk** (`/produk`, `/produk/tambah`, `/produk/edit`):
   - Disimpan di kolom `produk.supplier`, dapat dicari, difilter, dan ditampilkan di tabel katalog.
7. **Pembatalan Transaksi yang Aman** (`/transaksi/<id>/batal`):
   - Menggunakan transaksi atomik `BEGIN IMMEDIATE`, memvalidasi bahwa transaksi masih berstatus `'SELESAI'`, mengembalikan stok setiap item ke tabel `produk`, mencatat log retur `'MASUK'` di `riwayat_stok`, dan menyimpan alasan serta waktu pembatalan.
8. **Laporan Mutasi Stok Masuk & Stok Keluar** (`/stok`):
   - Mencatat setiap pergerakan stok (`MASUK` / `KELUAR`) saat tambah produk, edit stok, checkout penjualan, pembatalan transaksi, maupun penyesuaian/restok manual di halaman `/stok`.
9. **Halaman Profil Toko & Pengaturan Aplikasi** (`/pengaturan`):
   - Mengelola `nama_toko`, `tagline`, `alamat`, `telepon`, `pesan_struk`, dan `batas_stok_rendah` yang otomatis diterapkan pada navigasi, dashboard, dan struk cetak.
10. **Identitas Visual Sendiri & Halaman Cetak Rapi** (`static/css/style.css`, `templates/`):
    - Desain tema *Teal-Emerald* dengan tipografi `tabular-nums` untuk angka Rupiah, empty state pada semua tabel kosong, dialog konfirmasi sebelum hapus/batal, serta layout cetak (`@media print`) untuk struk transaksi, laporan transaksi, dan laporan mutasi stok.
11. **Validasi Form Lengkap & Pembayaran Tunai/QRIS/Debit** (`/kasir`):
    - Mendukung metode Tunai, QRIS (SVG dinamis sesuai nominal), dan Debit beserta validasi input integer, panjang karakter, stok, diskon, dan jumlah bayar di sisi server.

---

## 2. Perubahan Struktur Database (`schema.sql`)

1. **Tabel `produk`**:
   - Menambahkan kolom `supplier TEXT NOT NULL DEFAULT '-'`.
   - Menambahkan indeks `idx_produk_harga` pada kolom `harga`.
2. **Tabel `transaksi`**:
   - Menambahkan `metode_pembayaran` (`'Tunai'`, `'QRIS'`, `'Debit'`), `subtotal_kotor`, `diskon`, `status` (`'SELESAI'`, `'DIBATALKAN'`), `alasan_batal`, dan `dibatalkan_pada`.
   - Menambahkan indeks `idx_transaksi_status`.
3. **Tabel Baru `riwayat_stok`**:
   - Menyimpan audit trail stok (`produk_id`, `kode_produk`, `nama_produk`, `tipe` `MASUK`/`KELUAR`, `jumlah`, `stok_sebelum`, `stok_sesudah`, `referensi`, `keterangan`, `created_at`).
4. **Tabel Baru `pengaturan_toko`**:
   - Menyimpan profil toko tunggal (`id = 1`) meliputi `nama_toko`, `tagline`, `alamat`, `telepon`, `pesan_struk`, dan `batas_stok_rendah`.

Skrip `init_db.py` juga dilengkapi migrasi kolom otomatis (`PRAGMA table_info`) sehingga database lama tetap dapat diperbarui tanpa menghapus data yang sudah ada, sekaligus aman dijalankan berulang kali (`INSERT OR IGNORE`).

---

## 3. Query SQL Penting yang Digunakan

1. **Daftar Produk + Filter Rentang Harga (`INNER JOIN` & Parameterized `?`):**
   ```sql
   SELECT p.*, k.nama_kategori
   FROM produk p
   INNER JOIN kategori k ON p.kategori_id = k.id
   WHERE (p.kode_produk LIKE ? OR p.nama_produk LIKE ? OR p.supplier LIKE ?)
     AND p.harga >= ? AND p.harga <= ?
   ORDER BY p.nama_produk ASC;
   ```
2. **Lima Produk Terlaris (`SUM`, `GROUP BY`, `ORDER BY`, `LIMIT`):**
   ```sql
   SELECT d.produk_id, d.nama_produk, COALESCE(p.kode_produk, '-') AS kode_produk,
          SUM(d.jumlah) AS total_terjual, SUM(d.subtotal) AS total_omzet
   FROM detail_transaksi d
   INNER JOIN transaksi t ON t.id = d.transaksi_id
   LEFT JOIN produk p ON p.id = d.produk_id
   WHERE t.status = 'SELESAI'
   GROUP BY d.produk_id, d.nama_produk
   ORDER BY total_terjual DESC, total_omzet DESC
   LIMIT 5;
   ```
3. **Ringkasan Pendapatan per Tanggal (`GROUP BY date(...)`):**
   ```sql
   SELECT date(tanggal_transaksi) AS tanggal,
          COUNT(*) AS jumlah_transaksi,
          COALESCE(SUM(total_harga), 0) AS pendapatan
   FROM transaksi
   WHERE status = 'SELESAI'
   GROUP BY date(tanggal_transaksi)
   ORDER BY tanggal DESC
   LIMIT 7;
   ```
4. **Transaksi Atomik Checkout & Pengurangan Stok (`BEGIN IMMEDIATE`, `commit`, `rollback`):**
   ```sql
   UPDATE produk SET stok = stok - ? WHERE id = ? AND stok >= ?;
   ```
   Seluruh `INSERT transaksi`, `INSERT detail_transaksi`, `UPDATE produk`, dan `INSERT riwayat_stok` dijalankan dalam satu blok transaksi SQLite. Jika ada stok tidak mencukupi atau validasi gagal, `db.rollback()` membatalkan seluruh perubahan.
5. **Backup Database Konsisten (`sqlite3.Connection.backup`):**
   Dilakukan pada route `/backup/create` menggunakan `source.backup(destination)`.

---

## 4. Cara Instalasi dan Menjalankan Aplikasi

### Windows
```bash
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
python init_db.py
python app.py
```

### macOS / Linux
```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python init_db.py
python app.py
```

Buka browser pada alamat: **http://127.0.0.1:5000**

---

## 5. Cara Menguji Fitur Utama & Hasil Pengujian

Pengujian otomatis mencakup seluruh 14 skenario wajib dan fitur pengembangan tambahan menggunakan `unittest` (`tests/test_smartpos.py`) pada database terisolasi:

```bash
python -m unittest tests.test_smartpos -v
```

Ringkasan skenario yang teruji lulus (`Ran 10 tests ... OK`, log lengkap tersimpan pada `docs/hasil_pengujian.txt`):
- Pembuatan database dari awal dan idempotensi seed data.
- CRUD produk lengkap (`tambah`, `tampil`, `ubah`, `hapus`) serta penolakan kode duplikat dan produk yang memiliki riwayat transaksi.
- Pencarian produk, filter supplier, dan filter rentang harga.
- Checkout multi-produk dengan diskon nominal & persen, pengurangan stok, penolakan stok kurang/pembayaran kurang/diskon invalid, dan `rollback()` atomik.
- Snapshot `nama_produk` dan `harga_satuan` pada `detail_transaksi` tetap terjaga walau master produk diubah.
- Pembatalan transaksi mengembalikan stok dan mencatat mutasi stok masuk.
- Export Excel menghasilkan file `.xlsx` valid dengan 3 worksheet (`Ringkasan Transaksi`, `Detail Penjualan`, `Rekap Produk`).
- Backup database menggunakan `sqlite3.Connection.backup()` berhasil dibuat, diunduh, dan dibuka kembali sebagai file SQLite valid.
- Seluruh menu utama (`/`, `/kasir`, `/produk`, `/produk/tambah`, `/kategori`, `/transaksi`, `/stok`, `/backup`, `/pengaturan`) merespons `200 OK`.

---

## 6. Screenshot Hasil Aplikasi

| Halaman | Tampilan |
| --- | --- |
| Dashboard | ![Dashboard](screenshots/dashboard.png) |
| Kasir | ![Kasir](screenshots/kasir.png) |
| Daftar Produk | ![Produk](screenshots/produk.png) |
| Riwayat Transaksi | ![Transaksi](screenshots/transaksi.png) |
| Detail & Struk Transaksi | ![Detail Transaksi](screenshots/transaksi_detail.png) |
| Laporan Mutasi Stok | ![Mutasi Stok](screenshots/stok.png) |
| Backup Database | ![Backup](screenshots/backup.png) |
| Profil & Pengaturan Toko | ![Pengaturan](screenshots/pengaturan.png) |

Contoh artefak keluaran juga tersedia di folder:
- Excel Export: `exports/laporan_penjualan_*.xlsx`
- Backup Database: `backups/smartpos_backup_*.db`
- Log Pengujian: `docs/hasil_pengujian.txt`

---

## 7. Kendala yang Ditemukan dan Solusinya

1. **Template `transaksi.html` tidak lengkap & ketidaksesuaian kolom DB awal**:
   - *Kendala:* Pada kondisi awal folder kerja, `templates/transaksi.html` belum memiliki struktur `extends 'base.html'` maupun form filter/tombol export, dan database lama belum memiliki kolom baru (`metode_pembayaran`, `diskon`, `status`, `supplier`).
   - *Solusi:* Membangun ulang `transaksi.html` secara utuh dengan ringkasan, filter, cetak laporan, dan export Excel, serta menambahkan fungsi migrasi kolom aman pada `init_db.py`.
2. **Menjaga konsistensi laporan saat ada transaksi yang dibatalkan**:
   - *Kendala:* Jika transaksi dibatalkan, omzet harian, top 5 produk terlaris, dan rekap produk Excel tidak boleh ikut menghitung transaksi batal tersebut.
   - *Solusi:* Menambahkan filter `WHERE status = 'SELESAI'` di seluruh query agregasi pendapatan, produk terlaris, ringkasan harian, dan rekap produk Excel.
3. **Audit pergerakan stok agar selalu sinkron**:
   - *Kendala:* Perubahan stok terjadi di banyak titik (tambah produk, edit produk, checkout kasir, pembatalan transaksi, dan restok manual).
   - *Solusi:* Membuat helper terpusat `log_stock_movement()` yang dipanggil di dalam blok transaksi database yang sama dengan perubahan stok sehingga catatan mutasi selalu konsisten.

---

## 8. Pembagian Tugas Anggota Kelompok

| Anggota | Peran & Tanggung Jawab |
| --- | --- |
| `[Anggota 1]` | Desain skema SQLite, migrasi `init_db.py`, logika transaksi atomik & pembatalan |
| `[Anggota 2]` | Pengembangan route Flask, filter produk, diskon backend, laporan mutasi stok |
| `[Anggota 3]` | Perancangan UI/UX Bootstrap 5, halaman cetak struk/laporan, pengujian & dokumentasi |

---

## 9. Jawaban Pertanyaan Refleksi

1. **Mengapa harga pada `detail_transaksi` perlu disimpan ulang?**  
   Karena harga dan nama produk di tabel master `produk` dapat berubah sewaktu-waktu (misalnya kenaikan harga atau koreksi nama). Menyimpan *snapshot* `nama_produk` dan `harga_satuan` di `detail_transaksi` menjamin riwayat transaksi dan struk lama tetap akurat sesuai kondisi saat pembelian terjadi.

2. **Apa perbedaan `commit()` dan `rollback()`?**  
   `commit()` menyimpan seluruh perubahan dalam transaksi database secara permanen ke file SQLite, sedangkan `rollback()` membatalkan seluruh perubahan yang belum di-*commit* sehingga database kembali ke kondisi konsisten sebelum transaksi dimulai apabila terjadi error di tengah proses.

3. **Mengapa input pengguna harus menggunakan parameterized query (`?`)?**  
   Untuk mencegah serangan **SQL Injection** serta menghindari error sintaks akibat karakter khusus (seperti tanda kutip tunggal `'`). Driver `sqlite3` memperlakukan parameter `?` murni sebagai nilai data, bukan bagian dari perintah SQL.

4. **Mengapa stok harus diperiksa ulang di backend?**  
   Validasi frontend (JavaScript/HTML) dapat dilewati atau menjadi usang jika dua proses membaca stok yang sama secara bersamaan. Pemeriksaan stok di backend di dalam `BEGIN IMMEDIATE` serta klausa `WHERE id = ? AND stok >= ?` menjamin stok tidak pernah menjadi minus.

5. **Apa manfaat `INNER JOIN` pada aplikasi ini?**  
   `INNER JOIN` menghubungkan tabel yang berelasi berdasarkan kunci asing (misalnya `produk` dengan `kategori` untuk menampilkan nama kategori, atau `detail_transaksi` dengan `transaksi` untuk mengagregasi produk terlaris yang berstatus `SELESAI`) tanpa perlu menduplikasi data kategori di tabel produk.

6. **Apa risiko menyalin database aktif menggunakan copy file biasa?**  
   Jika proses lain sedang menulis transaksi atau menggunakan mode WAL/journal saat file disalin secara langsung di tingkat OS, salinan file bisa berada dalam kondisi setengah tertulis (*corrupt*) atau tidak sinkron. Metode `sqlite3.Connection.backup()` mengunci dan menyalin halaman database secara aman dan konsisten.

7. **Fitur apa yang paling sulit dibuat dan mengapa?**  
   Fitur **checkout dengan diskon + pembatalan transaksi yang terintegrasi dengan mutasi stok**, karena seluruh langkah (validasi stok, perhitungan diskon, pengurangan/pengembalian stok, pencatatan log `riwayat_stok`, dan pembaruan status transaksi) harus berjalan secara atomik menggunakan `BEGIN IMMEDIATE`, `commit()`, dan `rollback()` serta tetap menjaga agar transaksi yang dibatalkan tidak masuk ke perhitungan omzet dan produk terlaris.

8. **Jika aplikasi dikembangkan untuk banyak kasir, apa yang perlu diperbaiki?**  
   Diperlukan tabel `pengguna`/`kasir` dengan sistem autentikasi dan *role-based access control* (kasir vs admin), pencatatan `user_id` pada setiap transaksi dan mutasi stok, pengelolaan sesi/shift kasir (modal awal & tutup kas), serta mempertimbangkan database client-server (seperti PostgreSQL) atau konfigurasi SQLite WAL dengan *busy timeout* yang memadai apabila trafik penulisan paralel tinggi.
