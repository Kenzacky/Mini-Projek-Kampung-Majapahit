-- OPSIONAL. Aplikasi membuat semua tabel ini sendiri saat pertama terhubung, jadi file ini hanya perlu dijalankan bila
-- Anda ingin membuat tabelnya secara manual: Supabase > SQL Editor > New query > tempel isi file ini > Run.
-- Nama kolom memakai huruf besar-kecil persis seperti di aplikasi, karena itu WAJIB diberi tanda kutip ganda.
-- Aman dijalankan berulang kali (semua perintah memakai IF NOT EXISTS).

-- 1) Data kunjungan dari petugas loket. Kolom id menjadi nomor struk "ID #00001".
CREATE TABLE IF NOT EXISTS kunjungan_petugas (
    id                      SERIAL PRIMARY KEY,
    "Tanggal"               DATE    NOT NULL,
    "Kategori_Pengunjung"   TEXT    NOT NULL,
    "Saluran_Pemasaran"     TEXT    NOT NULL,
    "Asal_Kota"             TEXT    NOT NULL,
    "Jumlah_Pengunjung"     INTEGER NOT NULL CHECK ("Jumlah_Pengunjung" > 0),
    "Harga_Tiket_Per_Orang" INTEGER NOT NULL CHECK ("Harga_Tiket_Per_Orang" >= 0),
    "Total_Pendapatan"      BIGINT  NOT NULL CHECK ("Total_Pendapatan" >= 0),
    "Tingkat_Kepuasan"      DOUBLE PRECISION CHECK ("Tingkat_Kepuasan" BETWEEN 1 AND 5),
    "Dicatat_Oleh"          TEXT,
    "Waktu_Input"           TIMESTAMP
);
-- Jejak audit untuk fitur Kelola entri (siapa dan kapan terakhir mengoreksi sebuah baris).
ALTER TABLE kunjungan_petugas ADD COLUMN IF NOT EXISTS "Diubah_Oleh" TEXT;
ALTER TABLE kunjungan_petugas ADD COLUMN IF NOT EXISTS "Waktu_Ubah"  TIMESTAMP;

-- 2) Jawaban survei kepuasan mandiri (formulir publik lewat QR Code). Tanpa nama dan tanpa kontak pengunjung.
CREATE TABLE IF NOT EXISTS survei_kepuasan (
    id                    SERIAL PRIMARY KEY,
    "Waktu"               TIMESTAMP NOT NULL,
    "Rating"              INTEGER   NOT NULL CHECK ("Rating" BETWEEN 1 AND 5),
    "Ulasan"              TEXT,
    "Kategori_Pengunjung" TEXT
);

-- 3) Pengaturan desa: tarif tiket per kategori, target pendapatan bulanan, alamat aplikasi (satu baris, kunci 'konfigurasi').
CREATE TABLE IF NOT EXISTS pengaturan_desa (
    kunci       TEXT PRIMARY KEY,
    nilai       TEXT NOT NULL,
    diubah_oleh TEXT,
    waktu       TIMESTAMP
);

-- Keamanan: tabel di skema public Supabase ikut terbuka lewat REST API proyek bila RLS mati. Terlebih survei, karena
-- tabelnya menerima data dari halaman publik. Dengan RLS aktif dan tanpa policy, hanya koneksi database langsung
-- (peran postgres, dipakai aplikasi ini) yang bisa membaca dan menulis. Jangan dimatikan kecuali Anda paham akibatnya.
ALTER TABLE kunjungan_petugas ENABLE ROW LEVEL SECURITY;
ALTER TABLE survei_kepuasan   ENABLE ROW LEVEL SECURITY;
ALTER TABLE pengaturan_desa   ENABLE ROW LEVEL SECURITY;
