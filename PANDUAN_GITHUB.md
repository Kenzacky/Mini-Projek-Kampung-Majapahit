# Panduan: coba di komputer, lalu GitHub, database, dan aplikasi online

**Urutan singkat:** (0) coba dulu di komputer, (1-3) unggah ke GitHub, (4) siapkan database Supabase, (5-6) pasang online, (7) periksa, (8) pasang di ponsel / buat APK.
Nama repositori yang disarankan: **`bejijong-dashboard`** (private).

Panduan ini untuk folder `bejijong-dashboard/` di samping berkas ini. Isinya sudah siap diunggah: kode aplikasi, skema database,
data simulasi, `.gitignore`, dan pemeriksaan otomatis. **Tidak ada kata sandi, alamat database, atau akun login di dalamnya.**

## Gambaran besar: apa yang disimpan di mana

| Tempat | Isinya | Catatan |
|---|---|---|
| **GitHub** (repositori *private*) | Kode, skema tabel (`skema_supabase.sql`), data simulasi (`contoh/`), dokumentasi | Tidak menyimpan data kunjungan asli dan tidak menyimpan rahasia |
| **Supabase** (database Postgres) | Data kunjungan asli, hasil survei, pengaturan tarif/target, dan akun login (hanya hash kata sandi) | Isinya diisi lewat aplikasi, bukan lewat GitHub |
| **Streamlit Community Cloud** | Menjalankan `app.py` dari GitHub | Rahasia (alamat database dan kode setup) ditempel di *App settings > Secrets* |

Database tidak "dimasukkan" ke GitHub sebagai file hidup. GitHub hanya memegang **cetak birunya** (skema SQL) dan **data contoh**.
Data asli tetap di Supabase.

## Langkah 0. Coba dulu di komputer (belum perlu GitHub atau Supabase)

Tujuannya memastikan aplikasi dan akun login berjalan sebelum diunggah. Tanpa database, data tersimpan di berkas CSV lokal, cukup untuk uji coba.

1. Pasang **Python** 3.10 sampai 3.12 dari python.org. Di Windows, **centang "Add python.exe to PATH"** pada layar pertama pemasangan.
2. Ekstrak zip, buka folder `bejijong-dashboard` di VS Code (**File > Open Folder**), lalu buka terminal (**Terminal > New Terminal**).
   Semua perintah di bawah dijalankan **dari dalam folder itu**.
3. Pasang library (sekali saja, butuh internet):
   ```bash
   pip install -r requirements.txt
   ```
4. Jalankan aplikasi:
   ```bash
   python -m streamlit run app.py
   ```
   Browser terbuka di `http://localhost:8501`. **Ketik `python -m streamlit ...` utuh**; bagian `-m` bukan perintah sendiri.
5. Karena belum ada akun, halaman login menampilkan **Buat akun Admin Desa pertama**. Isi username (mis. `admin`, huruf kecil tanpa spasi),
   nama tampilan, dan kata sandi dua kali (minimal 10 karakter), lalu klik **Buat akun Admin Desa**. Di komputer sendiri **tidak perlu kode setup**
   selama halaman dibuka lewat `http://localhost:8501` (bukan lewat alamat "Network URL").
   Setelah itu masuk dengan username dan kata sandi tadi. Tidak ada berkas rahasia yang perlu dibuat dengan tangan.
6. Tambah petugas loket: **Pengaturan > Akun**. Isi username, nama, peran *Petugas Loket*, dan kata sandi. Di tab yang sama Admin Desa bisa
   mengganti kata sandi atau menonaktifkan akun.
7. Ingin melihat dashboard terisi? Hentikan dulu (Ctrl + C). Buat berkas `.streamlit/secrets.toml` (salin dari `secrets.toml.example`
   atau buat baru) berisi satu baris `FITUR_SIMULASI = true` **di baris paling atas, di atas bagian `[...]` apa pun**, simpan, jalankan ulang,
   lalu nyalakan **Mode Simulasi Presentasi** di sidebar. Mode ini memakai data contoh dan tidak menyentuh data asli.

Akun uji coba ini tersimpan di `akun_lokal.json` (hanya hash kata sandi; berkas ini sudah masuk `.gitignore` dan tidak ikut ke GitHub).
Hentikan dengan **Ctrl + C**.

**Bila tidak bisa masuk atau ada pesan aneh:**

| Yang tampak | Artinya | Yang dilakukan |
|---|---|---|
| Layar "Buat akun Admin Desa pertama" muncul lagi | Memang belum ada akun aktif. Biasanya folder berbeda dari sebelumnya (`akun_lokal.json` tidak ikut terbawa) | Isi formulirnya lagi. Pastikan `python -m streamlit run app.py` dijalankan dari folder `bejijong-dashboard` yang sama |
| Layar setup meminta "Kode setup" atau memberi kotak kuning soal `KODE_SETUP` | Halaman dibuka lewat alamat selain `localhost`, atau `secrets.toml` sudah berisi `DATABASE_URL`/`KODE_SETUP` | Buka lewat `http://localhost:8501`, atau tambahkan `KODE_SETUP = "kode-rahasia-minimal-8-karakter"` di baris paling atas `.streamlit/secrets.toml`, muat ulang, lalu isi kode itu |
| Merah "Username atau password salah" | Username atau kata sandi tidak cocok | Pakai username huruf kecil persis seperti saat dibuat. Lupa kata sandi: masuk sebagai Admin lain lalu **Pengaturan > Akun > Ganti kata sandi**. Bila hanya ada satu admin, hapus `akun_lokal.json` (khusus uji coba di komputer) lalu buat ulang lewat layar setup |
| "Terlalu banyak percobaan gagal" | Lima kali salah mengunci login 60 detik | Tunggu satu menit, lalu coba lagi |
| Kotak kuning di layar setup: "DATABASE_URL sudah diatur, tetapi database belum terjangkau" | `.streamlit/secrets.toml` lama (salinan contoh) masih berisi baris `DATABASE_URL` palsu | Buka `.streamlit/secrets.toml`, hapus baris `DATABASE_URL` itu (atau hapus berkasnya), simpan, muat ulang halaman |
| Kotak kuning "Database Supabase belum terhubung" | Normal saat uji lokal tanpa `DATABASE_URL`. Bila `DATABASE_URL` diisi tetapi masih nilai contoh, database memang tidak terjangkau | Abaikan saat uji lokal, atau hapus baris `DATABASE_URL` contoh itu. Data tersimpan di CSV lokal |
| Beranda berisi "Belum ada data kunjungan asli" | Normal, belum ada data | Pakai langkah 7 di atas, atau isi lewat menu **Input Data Pengunjung** |
| Berkas diubah tetapi tampilan tidak berubah | Aplikasi memuat pengaturan saat mulai | Ctrl + C, lalu jalankan lagi |
| `python` atau `pip` "is not recognized" | Python belum masuk PATH | Di Windows coba `py` sebagai pengganti `python`, atau pasang ulang Python dengan "Add to PATH" dicentang |
| `streamlit` "is not recognized" | Perintahnya tidak ada di PATH | Pakai `python -m streamlit run app.py` |

Bila masih gagal, salin seluruh pesan di terminal; pesan galatnya biasanya langsung menunjuk penyebabnya.

## Langkah 1. Siapkan komputer untuk GitHub

1. Pasang **Git** (git-scm.com). Cek dengan `git --version` di terminal.
2. Punya akun **GitHub**. Idealnya akun resmi desa/LP3SDM supaya kepemilikan kode jelas saat serah terima.
3. Ekstrak zip ini. Pastikan di dalam `bejijong-dashboard/` ada `app.py`, `.streamlit/`, dan `.github/`
   (folder berawalan titik bisa tersembunyi; di Windows aktifkan *Hidden items*).
4. Berkas buatan uji coba (Langkah 0), yaitu `akun_lokal.json`, `.streamlit/secrets.toml`, dan `data_input_petugas*.csv`, **tidak ikut terunggah bila memakai Git**, karena sudah tercantum di `.gitignore`.
   Bila mengunggah lewat browser, **jangan seret berkas-berkas itu**. Yang boleh naik hanya `secrets.toml.example`.

## Langkah 2. Buat repositori di GitHub

1. GitHub > **New repository**.
2. Nama: `bejijong-dashboard`. Pilih **Private**.
3. **Jangan** centang *Add a README*, *.gitignore*, atau *license* (berkas itu sudah ada di folder).
4. Klik **Create repository**, lalu salin alamatnya (`https://github.com/AKUN/bejijong-dashboard.git`).

## Langkah 3. Unggah kode (cara terminal, disarankan)

Buka terminal di dalam folder `bejijong-dashboard` (di VS Code: Terminal > New Terminal), lalu:

```bash
git init
git branch -M main
git add .
git status                 # PERIKSA: tidak boleh ada secrets.toml, akun_lokal.json, atau data_input_petugas*
git commit -m "Rilis pertama v1.0: dashboard Kampung Majapahit Bejijong"
git remote add origin https://github.com/AKUN/bejijong-dashboard.git
git push -u origin main
```

Ganti `AKUN` dengan nama akun GitHub. Bila diminta masuk, pakai **GitHub Desktop**, atau jalankan `gh auth login`,
atau buat *Personal Access Token* (Settings > Developer settings). Kalau memakai token dan push ditolak karena berkas
`.github/workflows`, beri token izin **workflow**.

`git status` sebelum commit adalah pagar pengaman terakhir. Daftar yang benar berisi 36 berkas:
`app.py`, `dokumen.py`, `buat_sandi.py` (alat opsional untuk akun cara lama), `requirements.txt`, `skema_supabase.sql`, `README.md`, `SERAH_TERIMA.md`, `.gitignore`,
`.streamlit/config.toml`, `.streamlit/secrets.toml.example`, `.github/workflows/pemeriksaan.yml`, `.github/workflows/apk.yml`, 5 berkas di `static/`, 15 berkas di `android/`, dan 4 berkas di `contoh/`.

### Alternatif tanpa Git (lewat browser)

Di repositori kosong: **Add file > Upload files**, lalu seret **isi** folder `bejijong-dashboard` (bukan folder luarnya),
termasuk folder `.streamlit`, `.github`, dan `contoh`. Satu unggahan maksimal 100 berkas, cukup untuk proyek ini.
Cara ini tidak membaca `.gitignore`, jadi periksa sendiri bahwa tidak ada `secrets.toml` yang ikut terseret.

Setelah unggah, buka tab **Actions** di GitHub. Pemeriksaan "Pemeriksaan" harus berakhir hijau (kode terkompilasi, skema SQL
dan data simulasi berhasil masuk ke Postgres sementara).

## Langkah 4. Siapkan database di Supabase

1. supabase.com > **New project**. Pilih region terdekat (mis. Singapore) dan buat kata sandi database yang kuat.
   Simpan di pengelola kata sandi, **bukan** di GitHub atau chat.
2. Klik **Connect**, pilih string **Session pooler** (mendukung IPv4), salin. Ganti `[YOUR-PASSWORD]` dengan kata sandi database.
   Karakter khusus di kata sandi diubah ke kode persen (`@` jadi `%40`, `#` jadi `%23`, `/` jadi `%2F`).
3. Tabel dibuat **otomatis** oleh aplikasi saat pertama terhubung. Bila ingin membuat manual: **SQL Editor > New query**,
   tempel isi `skema_supabase.sql`, **Run**. Aman diulang.
4. **Proyek uji saja:** untuk mengisi data simulasi, jalankan juga `contoh/seed_data_simulasi.sql` di SQL Editor
   (320 baris, aman diulang). Atau unggah `contoh/sample_desa_wisata.xlsx` lewat panel **Sumber Data & Filter Dashboard** di bagian atas **Analytics Dashboard**.
   Jangan mencampur data simulasi dengan database data asli desa. Bila terlanjur, hapus lewat
   `DELETE FROM kunjungan_petugas WHERE "Dicatat_Oleh" = 'impor:sample_desa_wisata.xlsx';` atau hapus per berkas di **Pengaturan > Kelola Data > Riwayat impor berkas** (khusus Admin Desa).
5. Data asli desa masuk lewat menu **Input Data Pengunjung** (petugas loket) atau impor Excel/CSV lewat panel **Sumber Data & Filter Dashboard** di Analytics Dashboard (templat kosong ada di Pengaturan > Kelola Data).

**Penting:** kata sandi database yang sempat tertulis di percakapan lama sebaiknya diganti sebelum go-live:
Supabase > Project Settings > Database > **Reset database password**. Lalu perbarui `DATABASE_URL` di Secrets.

## Langkah 5. Siapkan kode setup untuk akun admin pertama

Aplikasi tidak punya akun bawaan, dan akun tidak ditulis di Secrets. Akun disimpan di database (hanya hash kata sandi) dan dikelola dari
menu **Pengaturan > Akun**. Akun uji coba dari Langkah 0 hanya ada di komputer itu, jadi versi online memulai dari nol.

Agar orang asing yang kebetulan menemukan alamat aplikasi tidak bisa menjadi admin pertama, layar setup versi online meminta **kode setup**.
Karang satu kalimat rahasia minimal 8 karakter (mis. tiga kata acak), simpan di pengelola kata sandi, lalu tempel di Secrets pada Langkah 6
sebagai `KODE_SETUP`. Kode ini hanya dipakai sekali; setelah admin pertama dibuat, layar setup hilang dan baris `KODE_SETUP` boleh dihapus.

## Langkah 6. Pasang online di Streamlit Community Cloud

1. share.streamlit.io, masuk dengan akun GitHub, izinkan akses ke repositori `bejijong-dashboard` (termasuk yang *private*).
2. **Create app**: repositori `bejijong-dashboard`, branch `main`, *Main file path* `app.py`.
3. **Advanced settings > Secrets**, tempel (ganti isinya; contoh lengkap ada di `.streamlit/secrets.toml.example`):

```toml
DATABASE_URL = "postgresql://postgres.REF:KATA-SANDI@aws-0-REGION.pooler.supabase.com:5432/postgres?sslmode=require"
KODE_SETUP = "kode-rahasia-minimal-8-karakter"
```

   Dua baris ini harus berada di bagian paling atas, di atas bagian `[...]` apa pun.
4. **Deploy**. Setelah hidup, buka alamat aplikasi. Halaman login menampilkan **Buat akun Admin Desa pertama**: isi kode setup, username,
   nama, dan kata sandi. Lalu masuk dan buka **Pengaturan > Akun** untuk menambah akun petugas loket.
5. Masih di **Pengaturan**, isi *alamat aplikasi* (supaya QR survei benar), lalu cetak poster QR.

Akun cara lama (`[AKUN.xxx]` di Secrets dengan hash dari `python buat_sandi.py`) tetap didukung, tetapi tidak diperlukan.

## Langkah 7. Periksa hasilnya

- Buat admin pertama lewat layar setup, masuk, lalu semua 7 menu terbuka tanpa galat.
- **Pengaturan > Akun**: tambah satu akun petugas loket, keluar, lalu masuk sebagai petugas (menu Pengaturan hanya boleh menampilkan info bahwa pengelolaan akun khusus Admin Desa).
- Pengaturan menunjukkan database **terhubung**.
- Input satu kunjungan uji, lihat muncul di Dashboard, lalu hapus lewat Pengaturan > Kelola Data (Admin Desa).
- Buka alamat survei di ponsel (atau pindai QR), kirim satu rating.

## Langkah 8. Pasang di ponsel dan buat APK

Aplikasi web tidak berubah. Dua cara tambahan untuk membukanya seperti aplikasi:

**a. Layar utama ponsel (tanpa APK).** Buka alamat aplikasi di Chrome Android, ketuk menu titik tiga, pilih *Instal aplikasi* atau
*Tambahkan ke layar utama*. Di iPhone: Safari, tombol Bagikan, *Tambahkan ke Layar Utama*.

**b. APK Android (dibangun otomatis di GitHub).**
1. Di Streamlit Community Cloud, buka menu aplikasi > **Share** dan pastikan aplikasinya **Public** (aplikasi sudah punya login sendiri;
   aplikasi privat meminta masuk lewat Google/GitHub, dan itu ditolak di dalam WebView).
2. Di GitHub buka tab **Actions**, pilih **Bangun APK Android**, klik **Run workflow**, isi **app_url** dengan alamat aplikasi
   (`https://nama-aplikasi-anda.streamlit.app`), lalu jalankan.
3. Tunggu sekitar 5 sampai 10 menit sampai hijau. Buka proses itu, unduh **bejijong-dashboard-apk** di bagian *Artifacts*, ekstrak zip-nya
   menjadi `app-debug.apk`, kirim ke ponsel, lalu buka dan izinkan pasang dari sumber ini.
4. Bila proses merah, buka langkah yang gagal dan salin pesan galatnya. Ini workflow baru yang belum pernah dijalankan di GitHub,
   jadi bila ada galat pembangunan, kirim pesannya agar diperbaiki.

APK ini pembungkus: isinya tetap aplikasi web, jadi butuh internet, dan setiap pembaruan kode di GitHub otomatis tampil tanpa membuat APK baru.
Ini APK **debug** untuk dipasang langsung di ponsel petugas. Untuk Google Play diperlukan APK rilis dengan kunci tanda tangan milik desa.
Detail ada di `android/README.md`.

## Merawat dan memperbarui

- **Alamat aplikasi berubah?** Jalankan lagi workflow *Bangun APK Android* dengan alamat baru, lalu pasang APK yang baru.
- **Ubah kode:** edit, lalu `git add .`, `git commit -m "..."`, `git push`. Streamlit memasang ulang otomatis.
- **Cadangan data:** unduh CSV dari Kelola Data tiap bulan dan simpan di tempat aman.
- **Database dijeda:** proyek Supabase gratis dijeda bila tidak ada aktivitas sekitar 7 hari. Buka dashboard Supabase lalu **Resume project**.
- **Aplikasi tidur:** aplikasi gratis Streamlit tidur setelah sekitar 12 jam tanpa kunjungan. Membukanya lagi membangunkannya.
- **Rahasia ikut ter-commit?** Anggap bocor: ganti kata sandi database dan kata sandi akun (Pengaturan > Akun), lalu hapus berkas dari repositori.
  Menghapusnya di commit baru saja tidak cukup karena riwayat lama masih menyimpannya.

## Catatan untuk laporan

Struktur berkas di Lampiran A laporan belum mencantumkan beberapa tambahan di paket ini: `contoh/seed_data_simulasi.sql`,
`contoh/sample_desa_wisata.csv`, dan `.github/workflows/pemeriksaan.yml`. Selain itu, pengelolaan akun kini berada di dalam aplikasi
(layar setup admin pertama dan **Pengaturan > Akun**), sehingga uraian akun berbasis Secrets di laporan perlu disesuaikan bila ingin laporan dan aplikasi persis sama.
Aplikasi juga kini bisa dipasang di ponsel (folder `static/`) dan dibungkus menjadi APK (folder `android/`); bagian ini belum ada di laporan.
