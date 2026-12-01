-- MATERI 2: CREATE TABLE dan constraint
-- MATERI 9: PRIMARY KEY dan FOREIGN KEY
PRAGMA foreign_keys = ON;

-- Tabel kategori produk
CREATE TABLE IF NOT EXISTS kategori (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nama_kategori TEXT NOT NULL UNIQUE
);

-- Tabel master produk (dilengkapi kolom supplier/merek)
CREATE TABLE IF NOT EXISTS produk (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    kode_produk TEXT NOT NULL UNIQUE,
    nama_produk TEXT NOT NULL,
    supplier TEXT NOT NULL DEFAULT '-',
    kategori_id INTEGER NOT NULL,
    harga INTEGER NOT NULL CHECK (harga >= 0),
    stok INTEGER NOT NULL CHECK (stok >= 0),
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (kategori_id) REFERENCES kategori(id) ON DELETE RESTRICT ON UPDATE CASCADE
);

-- Tabel header transaksi penjualan (mendukung metode bayar, diskon, dan pembatalan)
CREATE TABLE IF NOT EXISTS transaksi (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    kode_transaksi TEXT NOT NULL UNIQUE,
    tanggal_transaksi TEXT NOT NULL,
    metode_pembayaran TEXT NOT NULL DEFAULT 'Tunai' CHECK (metode_pembayaran IN ('Tunai', 'QRIS', 'Debit')),
    subtotal_kotor INTEGER NOT NULL DEFAULT 0 CHECK (subtotal_kotor >= 0),
    diskon INTEGER NOT NULL DEFAULT 0 CHECK (diskon >= 0),
    total_harga INTEGER NOT NULL CHECK (total_harga >= 0),
    jumlah_bayar INTEGER NOT NULL CHECK (jumlah_bayar >= total_harga),
    kembalian INTEGER NOT NULL CHECK (kembalian >= 0),
    status TEXT NOT NULL DEFAULT 'SELESAI' CHECK (status IN ('SELESAI', 'DIBATALKAN')),
    alasan_batal TEXT NOT NULL DEFAULT '',
    dibatalkan_pada TEXT DEFAULT NULL
);

-- Tabel detail item transaksi (snapshot nama dan harga saat transaksi terjadi)
CREATE TABLE IF NOT EXISTS detail_transaksi (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    transaksi_id INTEGER NOT NULL,
    produk_id INTEGER NOT NULL,
    nama_produk TEXT NOT NULL,
    harga_satuan INTEGER NOT NULL CHECK (harga_satuan >= 0),
    jumlah INTEGER NOT NULL CHECK (jumlah > 0),
    subtotal INTEGER NOT NULL CHECK (subtotal >= 0),
    FOREIGN KEY (transaksi_id) REFERENCES transaksi(id) ON DELETE RESTRICT,
    FOREIGN KEY (produk_id) REFERENCES produk(id) ON DELETE RESTRICT
);

-- Tabel log mutasi stok masuk dan stok keluar
CREATE TABLE IF NOT EXISTS riwayat_stok (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    produk_id INTEGER NOT NULL,
    kode_produk TEXT NOT NULL,
    nama_produk TEXT NOT NULL,
    tipe TEXT NOT NULL CHECK (tipe IN ('MASUK', 'KELUAR')),
    jumlah INTEGER NOT NULL CHECK (jumlah > 0),
    stok_sebelum INTEGER NOT NULL CHECK (stok_sebelum >= 0),
    stok_sesudah INTEGER NOT NULL CHECK (stok_sesudah >= 0),
    referensi TEXT NOT NULL DEFAULT '',
    keterangan TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (produk_id) REFERENCES produk(id) ON DELETE CASCADE
);

-- Tabel profil toko dan pengaturan aplikasi (single-row id=1)
CREATE TABLE IF NOT EXISTS pengaturan_toko (
    id INTEGER PRIMARY KEY CHECK (id = 1),
    nama_toko TEXT NOT NULL DEFAULT 'SmartPOS Nusantara',
    tagline TEXT NOT NULL DEFAULT 'Point of Sale Cepat & Akurat',
    alamat TEXT NOT NULL DEFAULT 'Jl. Merdeka No. 10, Bandung',
    telepon TEXT NOT NULL DEFAULT '0812-3456-7890',
    pesan_struk TEXT NOT NULL DEFAULT 'Terima kasih telah berbelanja di toko kami!',
    batas_stok_rendah INTEGER NOT NULL DEFAULT 5 CHECK (batas_stok_rendah >= 0)
);

-- Indeks untuk mempercepat pencarian, filter tanggal, dan JOIN
CREATE INDEX IF NOT EXISTS idx_transaksi_tanggal ON transaksi(tanggal_transaksi);
CREATE INDEX IF NOT EXISTS idx_transaksi_status ON transaksi(status);
CREATE INDEX IF NOT EXISTS idx_produk_kategori ON produk(kategori_id);
CREATE INDEX IF NOT EXISTS idx_produk_harga ON produk(harga);
CREATE INDEX IF NOT EXISTS idx_detail_transaksi ON detail_transaksi(transaksi_id);
CREATE INDEX IF NOT EXISTS idx_detail_produk ON detail_transaksi(produk_id);
CREATE INDEX IF NOT EXISTS idx_riwayat_stok_produk ON riwayat_stok(produk_id);
CREATE INDEX IF NOT EXISTS idx_riwayat_stok_tanggal ON riwayat_stok(created_at);
