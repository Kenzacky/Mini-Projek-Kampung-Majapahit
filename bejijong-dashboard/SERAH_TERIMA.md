# Panduan Serah Terima

Sistem Informasi & Interactive Data Analytics Dashboard · Desa Wisata Kampung Majapahit Bejijong
Mitra: LP3SDM Sanggar Bhagaskara · Dikembangkan melalui program MSIB UNESA

Dokumen ini untuk dua pembaca: **penyerah** (pengembang yang memasang aplikasi) dan **Admin Desa** (yang memakainya sehari-hari). Rincian teknis ada di `README.md`.

---

## A. Apa yang diserahkan

Aplikasi web untuk mencatat kunjungan di loket, melihat dashboard dan rekomendasi, membuat laporan bulanan (PDF/Excel), dan mengumpulkan survei kepuasan lewat QR Code. Data tersimpan permanen di database PostgreSQL (Supabase).

| Yang dipakai | Fungsi | Sebaiknya dimiliki oleh |
|---|---|---|
| GitHub (repositori kode, **private**) | Menyimpan kode aplikasi | Akun resmi desa/LP3SDM |
| Supabase (database) | Menyimpan semua data kunjungan, survei, pengaturan | Akun resmi desa/LP3SDM |
| Streamlit Community Cloud | Menayangkan aplikasi di internet (gratis) | Akun resmi desa/LP3SDM |

Pastikan ketiganya terdaftar dengan **surel resmi desa atau LP3SDM**, bukan surel pribadi pengembang, supaya aplikasi tetap bisa dikelola setelah serah terima.

---

## B. Daftar langkah go-live (untuk penyerah)

Kerjakan berurutan dan centang satu per satu.

**1. Siapkan akun dan database**
- [ ] Buat proyek Supabase di akun milik desa. Pakai **kata sandi database baru** yang belum pernah dikirim lewat chat, surel, atau tangkapan layar. Bila kata sandi lama pernah dibagikan, atur ulang di *Database Settings > Reset database password*.
- [ ] Salin string koneksi dari tombol **Connect** (pakai *Session pooler* bila muncul `Network is unreachable`). Ganti `[YOUR-PASSWORD]` dengan kata sandi database. Karakter khusus pada kata sandi diubah ke kode persen (`@` jadi `%40`, `#` jadi `%23`, `/` jadi `%2F`, `:` jadi `%3A`).
- [ ] Tabel dibuat otomatis saat aplikasi pertama kali tersambung. Tidak perlu menjalankan SQL manual.

**2. Pasang kode**
- [ ] Buat repositori GitHub **private**. Unggah `app.py`, `dokumen.py`, `requirements.txt`, dan folder `.streamlit` (**tanpa** `secrets.toml`). Folder `contoh/`, `buat_sandi.py`, dan dokumen ini boleh ikut.
- [ ] Di share.streamlit.io pilih **Create app**, pilih repositori, isi *Main file path* dengan `app.py`, lalu **Deploy**.

**3. Buat akun login** (tidak ada akun bawaan; akun dibuat dari dalam aplikasi)
- [ ] Di Secrets (langkah 4) tambahkan `KODE_SETUP = "kode-rahasia-minimal-8-karakter"`. Kode ini hanya dipakai satu kali, untuk membuat Admin Desa pertama.
- [ ] Buka alamat aplikasi. Karena belum ada akun, halaman login menampilkan **Buat akun Admin Desa pertama**. Isi kode setup, username (huruf kecil, tanpa spasi), nama, dan kata sandi (minimal 10 karakter). Setelah itu layar setup hilang dan kode bisa dihapus dari Secrets.
- [ ] Masuk sebagai admin, lalu buka **Pengaturan > Akun** untuk menambah akun petugas loket (peran *Petugas Loket*), mengganti kata sandi, atau menonaktifkan akun. Satu akun per orang; jangan berbagi akun Admin.
- [ ] Peran **`Admin Desa`** punya hak penuh (tarif, hapus data, kelola akun). Peran **`Petugas Loket`** hanya melihat dan menginput.
- [ ] Hanya hash yang disimpan, bukan kata sandinya. Berikan kata sandi kepada orangnya langsung, jangan lewat grup chat.
- [ ] Cara lama (opsional): akun juga bisa ditulis di Secrets sebagai `[AKUN.xxx]` dengan hash dari `python buat_sandi.py`.

**4. Isi Secrets**
- [ ] Di Streamlit Cloud: *App settings > Secrets*. Tempel baris `DATABASE_URL = "..."` dan `KODE_SETUP = "..."` (keduanya di bagian paling atas). Contoh lengkap ada di `.streamlit/secrets.toml.example`.
- [ ] Opsional: `APP_URL = "https://nama-aplikasi.streamlit.app"` supaya QR survei langsung terisi.
- [ ] Simpan, tunggu aplikasi menyala ulang, lalu coba login.

**5. Pengaturan awal oleh Admin Desa** (menu **Pengaturan & Logout > Tarif & Target**)
- [ ] Isi **tarif tiket resmi** tiap kategori. Selama belum disimpan, aplikasi menampilkan peringatan bahwa tarif hanya nilai contoh.
- [ ] Isi **target pendapatan bulanan**.
- [ ] Isi **alamat aplikasi** (URL dari Streamlit) dan **tautan Google Form review** bila dipakai.

**6. Pastikan tidak ada data uji**
- [ ] Buka **Pengaturan > Kelola Data**. Bila ada data uji atau simulasi di bagian *Riwayat impor berkas*, hapus per berkas (hanya Admin Desa). Bila database baru dipakai untuk uji coba dan semua isinya data uji, gunakan **Hapus seluruh data kunjungan** (permanen, ada kotak konfirmasi).
- [ ] Hati-hati: berkas di folder `contoh/` adalah **simulasi**. Jangan diunggah ke database desa.

**7. Uji dari loket**
- [ ] Login sebagai petugas, isi satu entri di **Input Data Pengunjung**, pastikan struk tampil. Hapus entri uji itu lewat akun Admin (Kelola entri).
- [ ] Cetak QR survei (Analytics Dashboard > tab Survei Kepuasan, atau Beranda), tempel di pintu keluar, lalu pindai dengan ponsel untuk memastikan formulirnya terbuka.
- [ ] Buka aplikasi dari ponsel petugas untuk memastikan tampilannya nyaman.
- [ ] (Opsional) Pasang di ponsel petugas: Chrome > menu > *Tambahkan ke layar utama*, atau bangun APK lewat GitHub *Actions > Bangun APK Android* (isi alamat aplikasi; aplikasi Streamlit harus berstatus *Public*). Lihat README bagian 7B dan `android/README.md`.

---

## C. Pemakaian sehari-hari

**Petugas loket**
1. Login, buka **Input Data Pengunjung**.
2. Pilih kategori (tarif terisi otomatis), isi jumlah pengunjung, saluran, asal kota, dan kepuasan bila ada, lalu **Simpan**.
3. Struk bernomor muncul; bisa diunduh atau ditunjukkan ke pengunjung.
4. Salah ketik? Minta Admin memperbaiki lewat **Kelola entri**. Petugas tidak bisa mengubah atau menghapus.

**Admin Desa**
- **Laporan bulanan**: menu *Laporan Ringkas*, unduh PDF atau Excel.
- **Data historis**: unggah Excel/CSV lewat panel *Sumber Data & Filter* di Analytics Dashboard. Template ada di *Pengaturan > Kelola Data > Unduh template Excel* (kolom dan pilihan sudah disiapkan; tidak ada baris contoh). Data langsung tersimpan permanen, dan unggahan berkas yang sama dua kali tidak menggandakan data.
- **Koreksi atau hapus entri**: *Kelola entri* (Input Data) atau hapus per berkas impor di *Kelola Data*.
- **Tarif dan target**: *Tarif & Target*. Perubahan tarif tidak mengubah entri lama.

---

## D. Perawatan rutin

| Hal | Yang perlu dilakukan |
|---|---|
| **Cadangan data** | Setiap bulan, unduh **Pengaturan > Kelola Data > Unduh data input petugas (CSV)** dan simpan di tempat terpisah (Google Drive desa). Paket gratis Supabase tidak bisa diandalkan sebagai satu-satunya salinan. |
| **Database gratis bisa dijeda** | Menurut [dokumentasi Supabase](https://supabase.com/docs/guides/platform/free-project-pausing), proyek paket gratis dijeda bila hampir tidak ada aktivitas selama 7 hari, dan pemilik mendapat surel peringatan sekitar seminggu sebelumnya. Dijeda bukan dihapus: buka dashboard Supabase lalu **Resume project** (bisa dipulihkan sampai 1 tahun). Pemakaian harian oleh petugas biasanya sudah cukup menjaganya aktif; di musim sepi, buka aplikasi minimal beberapa kali seminggu atau pertimbangkan paket berbayar. |
| **Aplikasi "tertidur"** | Menurut [dokumentasi Streamlit](https://docs.streamlit.io/deploy/streamlit-community-cloud/manage-your-app), aplikasi tanpa kunjungan 12 jam akan tidur. Siapa pun yang membuka tautannya bisa membangunkannya dengan tombol **Yes, get this app back up!** (butuh beberapa menit). Beri tahu petugas agar tidak panik. |
| **Petugas berhenti / lupa kata sandi** | Admin Desa: **Pengaturan > Akun**, pilih akunnya lalu *Ganti kata sandi* atau *Nonaktifkan akun*. |
| **Pergantian kata sandi database** | Perbarui `DATABASE_URL` di Secrets. Aplikasi mencoba sambungan baru pada tampilan berikutnya; bila masih galat, *Reboot app* dari menu Streamlit. |
| **Peringatan di aplikasi** | Banner kuning "Database belum terhubung" berarti entri sementara disimpan di file lokal dan dikirim otomatis begitu database pulih. Pesannya memuat penyebab dan saran perbaikan. File lokal di layanan gratis bisa hilang bila aplikasi restart, jadi segera perbaiki sambungannya. |

---

## E. Keamanan: yang perlu dijaga

- `secrets.toml` dan isi Secrets **tidak boleh** masuk GitHub, surel, atau grup chat. File itu sudah ada di `.gitignore`.
- Gunakan kata sandi panjang (kalimat sandi) dan **satu akun per orang**. Jangan berbagi akun Admin.
- Hanya orang yang perlu mengubah tarif dan menghapus data yang diberi peran `Admin Desa`.
- Halaman survei (`?survei=1`) memang terbuka untuk umum tanpa login, dengan pembatas laju sederhana. Isi ulasannya teks bebas; jangan menjadikan rating survei satu-satunya dasar keputusan.
- Data yang dicatat tidak memuat nama pengunjung. Tetap hindari menyimpan data pribadi di kolom bebas.
- Bila ada dugaan kata sandi bocor: ganti hash akun yang bersangkutan, dan bila `DATABASE_URL` ikut terlihat pihak lain, atur ulang kata sandi database di Supabase lalu perbarui Secrets.

---

## F. Bila ada masalah

1. Lihat tabel pemecahan masalah di `README.md` bagian 8.
2. Di aplikasi: **Pengaturan > Tentang Aplikasi > Pemeriksa pustaka** menunjukkan pustaka yang belum terpasang (QR, PDF, database).
3. Di Streamlit Cloud: *Manage app > Cloud logs* menampilkan log server.
4. Galat `password authentication failed`: kata sandi di `DATABASE_URL` tidak sama dengan kata sandi database saat ini; salin ulang dari Supabase **Connect** atau atur ulang kata sandi database.

## G. Batasan yang perlu diketahui

- Rekomendasi dan insight dihitung dari data aktif; ini pola (korelasi), bukan bukti sebab-akibat. Jadikan bahan diskusi, uji dengan langkah kecil.
- Belum ada data okupansi homestay dan paket wisata, jadi saran kapasitas memakai beban kunjungan harian.
- Peta asal pengunjung memakai koordinat perkiraan pusat kota dan butuh internet untuk memuat peta dasar.
- Hanya dua tingkat peran: Admin Desa dan petugas. Catatan percobaan login salah disimpan di memori server dan hilang saat aplikasi restart.
