# Sistem Informasi & Interactive Data Analytics Dashboard
Desa Wisata Kampung Majapahit Bejijong · Mitra: LP3SDM Sanggar Bhagaskara · Proyek MSIB D4 Manajemen Informatika UNESA

> **Akan diserahkan ke pihak desa? Mulai dari [`SERAH_TERIMA.md`](SERAH_TERIMA.md)**: daftar langkah go-live, pembuatan akun, perawatan, dan hal yang perlu diketahui. README ini berisi rincian teknis.

Aplikasi web berbasis Streamlit dengan 7 menu: Beranda, Analytics Dashboard, Eksplorasi Data (EDA),
Rekomendasi Strategis, Laporan Ringkas, Input Data Pengunjung, dan Pengaturan & Logout.

**Versi 1.0** (rilis pertama) menyediakan: kartu KPI dengan persentase naik/turun bulan ini dibanding bulan lalu, target pendapatan bulanan beserta proyeksi,
kotak insight otomatis, peta asal kota pengunjung, tarif tiket otomatis dan struk digital bernomor ID di loket, edit/hapus entri oleh admin,
survei kepuasan publik lewat QR Code, mode simulasi presentasi yang terpisah dari data asli, dan laporan bulanan siap cetak (PDF dan Excel).
Ringkasannya ada di bagian 5A.

## 1. Isi folder

```
bejijong-dashboard/
├── app.py                  aplikasi utama (login, 7 menu, analitik, penyimpanan database, survei publik)
├── dokumen.py              pembuat QR Code, struk PNG, poster QR survei, dan laporan bulanan PDF
├── buat_sandi.py           pembuat hash kata sandi untuk akun login (python buat_sandi.py)
├── SERAH_TERIMA.md        panduan serah terima ke pihak desa (checklist go-live dan perawatan)
├── contoh/                 khusus uji coba/presentasi: data simulasi dan pembuatnya (TIDAK diimpor otomatis)
│   ├── generate_data.py    pembuat data contoh
│   ├── sample_desa_wisata.xlsx data simulasi 320 baris (untuk diunggah lewat panel Sumber Data & Filter Dashboard)
│   ├── sample_desa_wisata.csv  data simulasi yang sama dalam format CSV
│   └── seed_data_simulasi.sql  data simulasi yang sama dalam bentuk SQL (Supabase > SQL Editor), aman dijalankan berulang
├── data_masuk/             (opsional, buat sendiri) Excel/CSV di sini diimpor otomatis; tidak ikut ke GitHub
├── data_input_petugas.csv  (dibuat aplikasi) penyimpanan lokal bila database belum terhubung; dikirim otomatis ke database nanti
├── static/                 manifest dan ikon agar aplikasi web bisa dipasang di layar utama ponsel (PWA)
├── android/                proyek APK Android pembungkus (WebView); cara membangunnya ada di android/README.md
├── skema_supabase.sql      pembuatan 3 tabel (kunjungan, survei, pengaturan) secara manual (opsional)
├── requirements.txt        daftar library (sqlalchemy, psycopg2-binary, segno, fpdf2, Pillow, dll.)
├── .gitignore              mencegah secrets.toml dan data lokal ikut ke GitHub
├── .github/workflows/pemeriksaan.yml  pemeriksaan otomatis di GitHub (kompilasi kode, skema SQL, data simulasi)
├── .github/workflows/apk.yml  membangun APK Android di GitHub (dijalankan manual: Actions > Bangun APK Android)
├── README.md               panduan ini
└── .streamlit/
    ├── config.toml         tema warna Majapahit (mengunci tampilan terang)
    ├── secrets.toml.example contoh isi rahasia: database, akun login, fitur opsional
    └── secrets.toml        (dibuat sendiri, rahasia, tidak ikut ke GitHub)
```

Folder `.streamlit` harus berada di samping `app.py`, dengan nama persis seperti itu (diawali titik).

## 2. Menjalankan di komputer (VS Code)

Prasyarat: Python 3.9 atau lebih baru dan VS Code. Cek versi Python dengan `python --version`.

1. Ekstrak zip, lalu di VS Code pilih **File > Open Folder** dan buka folder `bejijong-dashboard`.
2. Buka terminal VS Code (**Terminal > New Terminal**).
3. Buat lingkungan virtual agar library tidak bercampur dengan proyek lain:
   - Windows: `python -m venv .venv` lalu `.venv\Scripts\activate`
   - macOS/Linux: `python3 -m venv .venv` lalu `source .venv/bin/activate`
   - Bila VS Code menanyakan interpreter, pilih yang berada di `.venv`.
4. Pasang library: `pip install -r requirements.txt`
5. Tidak perlu membuat akun lebih dulu. Jalankan aplikasi (langkah 6); bila belum ada akun, halaman login menampilkan layar **Buat akun Admin Desa pertama** (di komputer sendiri tanpa kode setup). Lihat bagian 3.
6. Jalankan aplikasi: `streamlit run app.py`
7. (Opsional, hanya untuk uji coba) Buat ulang data contoh: `python contoh/generate_data.py`

Browser akan terbuka di `http://localhost:8501`. Hentikan aplikasi dengan `Ctrl + C` di terminal.

## 3. Akun login

Aplikasi **tidak punya akun atau kata sandi bawaan**. Akun disimpan sebagai **hash** (bukan kata sandi) di database, dan dikelola dari dalam aplikasi:

1. **Admin Desa pertama** dibuat lewat layar setup yang muncul otomatis di halaman login selama belum ada akun aktif.
   - Di komputer sendiri (`http://localhost:8501`) dan tanpa `DATABASE_URL`: tidak perlu kode. Akun disimpan di `akun_lokal.json` (hanya untuk uji coba, sudah masuk `.gitignore`).
   - Online, atau bila `DATABASE_URL` sudah diatur: layar setup meminta **kode setup**. Tambahkan `KODE_SETUP = "kode-rahasia-minimal-8-karakter"` di Secrets (di atas semua bagian lain), muat ulang halaman, lalu isi kode itu di layar setup. Kode ini mencegah orang lain yang kebetulan menemukan alamat aplikasi menjadi admin pertama. Setelah ada satu akun aktif, layar setup hilang; kode bisa dihapus dari Secrets.
2. **Akun berikutnya** (petugas loket, admin tambahan) dibuat oleh Admin Desa di **Pengaturan > Akun**: tambah akun, ganti kata sandi, nonaktifkan atau aktifkan kembali. Akun yang dinonaktifkan langsung keluar dari sesinya pada klik berikutnya. Satu-satunya Admin aktif dan akun yang sedang dipakai tidak bisa dinonaktifkan.
3. Peran persis **`Admin Desa`** memberi hak penuh: ubah tarif dan target, edit dan hapus entri, kelola data dan akun. Peran lain (`Petugas Loket`) boleh melihat semua menu dan menginput data, tanpa hak mengubah atau menghapus.
4. Kata sandi minimal 10 karakter. Percobaan login gagal dikunci 60 detik setelah 5 kali salah.

**Cara lama (tetap didukung):** akun juga bisa ditulis di Secrets sebagai bagian `[AKUN.username]` dengan hash dari `python buat_sandi.py`. Bila username sama ada di database dan Secrets, yang di database berlaku. Contohnya:

```toml
[AKUN.admin]
nama = "Nama Admin Desa"
peran = "Admin Desa"
sandi_hash = "pbkdf2_sha256$600000$...$..."
```

- Membuat hash untuk cara lama: jalankan `python buat_sandi.py`, jawab pertanyaannya (kata sandi tidak tampil di layar, minimal 10 karakter). **Skrip hanya mencetak blok akun; akun baru berlaku setelah blok itu ada di Secrets.** Untuk uji coba di komputer, jawab `Y` pada pertanyaan terakhir: skrip menyimpannya sendiri ke `.streamlit/secrets.toml` dan memeriksa bahwa kata sandinya cocok. Untuk online, tempel blok yang tercetak ke Secrets. Yang disimpan hanya **hash** (PBKDF2-SHA256, 600.000 putaran), bukan kata sandinya.
- Alternatif yang kurang aman: `sandi = "teks biasa"` sebagai ganti `sandi_hash`.
- Cara lama: Username huruf kecil tanpa spasi. Lupa kata sandi atau petugas berhenti: buat hash baru atau hapus bagian `[AKUN.xxx]`-nya, simpan Secrets.
- Pembatas percobaan: 5 kali salah untuk satu username mengunci username itu selama 60 detik di seluruh server (bukan hanya satu tab). Sesi otomatis berakhir setelah 30 menit tanpa aktivitas (`DURASI_IDLE_MENIT`).

## 4. Alur demo untuk presentasi (sekitar 7 menit)

> Mode Simulasi **mati secara bawaan** dan tombolnya tidak tampil. Untuk presentasi, tambahkan `FITUR_SIMULASI = true` di Secrets (di atas semua bagian `[AKUN...]`), lebih baik pada salinan aplikasi terpisah dari yang dipakai desa.

Secara bawaan aplikasi hanya menampilkan **data asli** (database Supabase, atau CSV lokal bila database belum diatur), sehingga pada pemakaian pertama semua menu
menampilkan layar "belum ada data". Untuk presentasi tanpa data nyata, nyalakan **🎭 Mode Simulasi Presentasi** di sidebar. Data contoh tampil dengan
spanduk kuning "bukan data asli desa", tidak pernah bercampur dengan data asli, tidak menulis apa pun ke database, dan laporan PDF yang dibuat dalam mode ini diberi label SIMULASI.

1. **Login** dengan akun yang Anda buat (bagian 3). Tunjukkan juga pesan error saat password salah.
2. **Beranda**: jelaskan proyek, mitra, dan panduan penggunaan.
3. **Analytics Dashboard**: tunjukkan 4 KPI dan sorotan otomatis, buka panel **📊 Sumber Data & Filter Dashboard** di atas halaman, persingkat rentang tanggal (misalnya 3 bulan terakhir) agar kartu KPI menampilkan persentase naik/turun dibanding periode sebelumnya, ubah filter lain, buka tiga tab, lalu unduh Excel dan CSV.
4. **Eksplorasi Data (EDA)**: tab Kualitas Data (aturan data lolos), Pola Waktu (bulan puncak berwarna emas), Segmentasi.
5. **Rekomendasi Strategis**: bacakan satu saran prioritas tinggi, lalu mainkan simulasi anggaran (ubah anggaran dan bobot).
6. **Laporan Ringkas**: tunjukkan narasi otomatis dan unduh laporan Excel.
7. **Input Data Pengunjung**: pilih kategori untuk menunjukkan harga yang terisi otomatis, simpan, lalu tunjukkan struk bernomor beserta QR-nya. Dalam Mode Simulasi struk hanya contoh (`SIMULASI-001`) dan tidak disimpan. Untuk menunjukkan angka dashboard ikut berubah, matikan simulasi, simpan satu entri uji, lalu hapus lewat **Kelola entri** (login `admin`) setelah presentasi.
8. **Pengaturan & Logout**: tunjukkan tab Profil & Sesi (riwayat aktivitas), Kelola Data (template Excel, cadangan CSV), Tentang Aplikasi (FAQ), lalu akhiri sesi.

Beranda juga memuat KPI bulan terakhir vs bulan sebelumnya, tren bulanan, dan saran prioritas teratas.
Setiap halaman punya tombol "Pindah ke menu lain" di bagian bawah, jadi menu bisa dipindah tanpa sidebar. Ketujuh menu selalu tampil di sana; halaman yang sedang dibuka ditandai 📍, berwarna **merah terakota solid**, dan tidak bisa diklik, sedangkan menu lain berlatar putih bersih. Menu berikutnya yang disarankan hanya dibedakan lewat label "Lanjut: ... →".

## 5. Memakai data nyata desa

1. Siapkan file Excel (.xlsx) atau CSV dengan nama kolom persis berikut (urutan bebas):
   `Tanggal`, `Kategori_Pengunjung`, `Saluran_Pemasaran`, `Asal_Kota`, `Jumlah_Pengunjung`,
   `Harga_Tiket_Per_Orang`, `Total_Pendapatan`, `Tingkat_Kepuasan`.
   Bila `Total_Pendapatan` tidak ada, aplikasi menghitungnya dari jumlah x harga.
2. Cara cepat: unggah file lewat panel **Sumber Data & Filter Dashboard** di bagian atas **Analytics Dashboard**. Data **langsung tersimpan permanen**: di database bila sudah terhubung, atau di file `data_input_petugas.csv` bila belum (lihat bagian 5B), dan dipakai semua menu. Header boleh memakai garis bawah (`Asal_Kota`) atau label baca (`Asal Kota`, `Harga Tiket / Orang`), huruf besar-kecil bebas. Template kosong bisa diunduh di **Pengaturan > Kelola Data**.
3. Cara tetap: taruh berkas Excel/CSV di folder `data_masuk/` (dibuat sendiri di samping `app.py`). Isinya diimpor otomatis saat aplikasi dibuka: ke database bila terhubung, atau ke `data_input_petugas.csv` bila belum. Berkas contoh di folder `contoh/` **tidak** ikut diimpor.
4. Buka menu **Eksplorasi Data > Kualitas Data** untuk melihat baris yang melanggar aturan, misalnya salah ketik nama saluran.
5. Bila nama kategori, saluran, atau kota di data desa berbeda dari daftar baku, ubah daftar `PILIHAN_KATEGORI`, `PILIHAN_SALURAN`, dan `PILIHAN_KOTA` di bagian atas `app.py`.

Data yang diinput petugas lewat form tersimpan di database PostgreSQL bila `DATABASE_URL` sudah diatur (lihat bagian 6). Bila belum, tersimpan di `data_input_petugas.csv` di samping `app.py`. Cadangannya bisa diunduh, atau dihapus seluruhnya, di **Pengaturan > Kelola Data**.

## 5B. Penyimpanan otomatis (Excel, CSV, dan lainnya)

Semua data yang masuk lewat berkas tersimpan permanen tanpa tombol tambahan dan tetap ada setelah refresh atau restart:

- **Database terhubung** (`DATABASE_URL`, bagian 6): tersimpan di tabel `kunjungan_petugas`.
- **Database belum diatur atau sedang terputus**: tersimpan di `data_input_petugas.csv` di samping `app.py`. Begitu database terhubung, isinya dikirim **otomatis** ke database tanpa data ganda. Di hosting gratis file lokal bisa hilang saat server restart, jadi isi `DATABASE_URL` untuk penyimpanan yang benar-benar permanen.

| Sumber data | Yang terjadi |
|---|---|
| Unggah di **Analytics Dashboard** | Langsung tersimpan permanen (kotak **Simpan permanen ...** dicentang secara bawaan; tujuannya database, atau CSV lokal bila database belum terhubung). Bila dimatikan, berkas hanya menjadi pratinjau dan bisa disimpan nanti dengan tombol **Simpan unggahan ini secara permanen**. |
| Isi folder `data_masuk/` | Diimpor otomatis **sekali** saat aplikasi dibuka (ke database, atau ke CSV lokal bila belum terhubung). Berkas yang isinya berubah diimpor lagi (hanya baris barunya). `contoh/sample_desa_wisata.xlsx` tidak diimpor kecuali `IMPOR_SAMPEL_OTOMATIS = True` di `app.py` (hanya untuk uji coba). |
| CSV lokal (`data_input_petugas.csv`, `data_survei.csv`) dan `pengaturan_desa.json` | Dikirim otomatis ke database setiap kali database terhubung (misalnya setelah internet pulih), lalu CSV diarsipkan sebagai `*_terkirim_<waktu>.csv`. `pengaturan_desa.json` adalah antrean pengaturan yang disimpan saat database putus: bila lebih baru dari isi database ia menggantikannya, bila lebih lama ia dibuang, lalu berkasnya dihapus. |
| Form Input Data Pengunjung dan survei QR | Langsung ke database (cadangan CSV bila database sedang tidak terjangkau). |

Format berkas yang dibaca: Excel `.xlsx`, `.xlsm`, `.xls` (semua lembar yang memuat kolom wajib digabung; baris judul di atas header dilewati), `.csv`, `.tsv`, `.txt` (pemisah koma, titik koma, tab, atau `|` dikenali otomatis), dan `.json`. Penulisan Indonesia ikut dipahami: `Rp 15.000`, `1.250.000`, `4,5`, tanggal `15/01/2026` (hari lebih dulu), dan `7 Januari 2026`.

Aturan yang perlu diketahui:
- **Tanpa data ganda.** Setiap baris hasil impor diberi penanda `impor:<nama berkas>` di kolom *Dicatat Oleh*. Mengunggah berkas bernama sama lagi hanya menambah baris yang belum ada (dibandingkan per tanggal, kategori, saluran, kota, jumlah, harga, dan total). Dua orang yang mengunggah bersamaan juga tidak menghasilkan data ganda. Berkas dengan nama berbeda dianggap sumber berbeda, jadi jangan mengunggah data yang sama dengan dua nama.
- **Baris yang melanggar aturan tabel tidak dimasukkan**: jumlah harus bilangan bulat lebih dari 0, harga dan total tidak negatif, tanggal valid tahun 2000 sampai 2100. Kepuasan di luar 1 sampai 5 dikosongkan. Jumlah baris yang dilewati ditampilkan sebagai catatan setelah unggah. Sel teks kosong (kategori, saluran, kota) diisi `Tidak diketahui`.
- **Lihat dan hapus per berkas** di **Pengaturan > Kelola Data > Riwayat impor berkas** (hapus hanya untuk Admin Desa). Berkas bawaan proyek yang dihapus tidak diimpor ulang otomatis; penandanya tersimpan di tabel `pengaturan_desa` (kunci `impor_berkas`), atau di `impor_tercatat.json` bila belum ada database. Unggah manual bila ingin memasukkannya lagi.
- **`contoh/sample_desa_wisata.xlsx` adalah data simulasi** dan tidak diimpor otomatis. Jangan mengunggahnya ke database desa yang sudah dipakai. Bila data simulasi atau data uji sudah terlanjur masuk, hapus per berkas di **Pengaturan > Kelola Data > Riwayat impor berkas**.
- Baris hasil impor ikut dihitung di semua menu analisis, tetapi tidak dicampur ke daftar *Entri terbaru dari petugas* dan tabel *Kelola entri* (centang **Sertakan data impor berkas** untuk mengoreksinya).
- Berkas yang sama tidak digandakan antar tempat penyimpanan: bila sebelumnya diimpor ke CSV lokal lalu database terhubung, pengiriman otomatis membandingkan per berkas, bukan per waktu input.
- Mode Simulasi tidak pernah menyimpan atau mengirim apa pun ke database maupun CSV.
- Skema database tidak berubah; tidak perlu menjalankan ulang `skema_supabase.sql`.

## 5A. Fitur analitik dan cara memakainya

**Beranda dan Dashboard**
- Kartu KPI bulan berjalan membandingkan tanggal 1 sampai hari ini dengan **rentang tanggal yang sama** di bulan lalu (bukan bulan penuh, agar adil). Pembanding hanya muncul bila bulan lalu punya data.
- *Target pendapatan bulanan* tampil sebagai progress bar, dengan proyeksi akhir bulan (laju harian rata-rata dikali jumlah hari; baru muncul setelah hari ke-5; ini estimasi, bukan jaminan).
- *Insight otomatis* menulis temuan dari data: hari terpadat (butuh data 14 hari atau lebih), saluran dengan rombongan terbesar bulan ini (minimal 3 kunjungan), perubahan pendapatan, kota asal terbanyak, pencapaian target, dan rating survei.
- Tab **🗺️ Peta Asal Pengunjung** memetakan kota asal (koordinat kota ada di `KOORDINAT_KOTA` di `app.py`, mencakup 37 kota/kabupaten di Jawa Timur dan sekitarnya, termasuk Nganjuk, Tulungagung, Trenggalek, Ponorogo, Pacitan, Ngawi, Magetan, Lumajang, Bondowoso, Situbondo, Bangkalan, Sampang, Pamekasan, dan Sumenep; koordinatnya perkiraan titik pusat kota. Kota baru yang ditambahkan di sana otomatis ikut muncul di pilihan **Asal kota** pada form Input Data). Wisatawan mancanegara tidak digambar. Peta dasar dimuat dari internet.

**Tampilan (UI)**
- Font *Plus Jakarta Sans* untuk teks dan komponen, *Playfair Display* untuk judul (dimuat dari Google Fonts; bila komputer offline otomatis memakai font sistem dan Georgia). Kartu KPI, grafik, dan panel bersudut 16 px dengan bayangan lembut. Palet warnanya bertema Majapahit.
- Sidebar sengaja ringan: logo desa, kartu akun aktif, 7 menu, dan sakelar Mode Simulasi Presentasi. Pengunggah file dan seluruh filter (rentang tanggal, kategori, saluran, asal kota, serta kotak *Sertakan data input petugas* pada mode unggahan) ada di panel **📊 Sumber Data & Filter Dashboard** di atas Analytics Dashboard. Panel tertutup secara bawaan dengan ringkasan filter di bawahnya, dan terbuka otomatis bila belum ada data.
- Semua tabel dan grafik menampilkan nama kolom tanpa garis bawah (misalnya *Kategori Pengunjung*, *Harga Tiket / Orang*) lewat kamus `LABEL_KOLOM` dan `rapikan_nama_kolom()`. Itu hanya untuk tampilan: database, CSV, dan ekspor Excel tetap memakai nama kolom asli (`KOLOM_WAJIB` / `KOLOM_LENGKAP`).

**Input Data (loket tiket)**
- Tata letak dua kolom ala kasir: formulir di kiri (1 Waktu & Kategori, 2 Asal & Saluran Promosi, 3 Jumlah & Tarif Tiket, lalu tombol **💾 Simpan Data Kunjungan** selebar kolom), dan di kanan kartu **Pratinjau Transaksi** yang ikut berubah saat formulir diisi. Setelah disimpan, kartu itu diganti **Bukti Kunjungan Digital** di samping formulir (tanpa menggulir). Di layar kecil, kolom kanan pindah ke bawah formulir.
- Memilih kategori mengisi **harga tiket otomatis** dari tarif resmi. Petugas cukup mengisi jumlah orang.
- Setelah tersimpan muncul **struk digital bernomor `ID #00041`** dengan kode QR referensi dan tombol unduh (PNG dan teks). Bila database sedang tidak terjangkau, struk bernomor `LOKAL-...` dan diberi peringatan.
- Bagian **🛠️ Kelola entri** (hanya peran *Admin Desa*) berupa tabel yang bisa diedit: ubah jumlah, harga, kategori, dan lainnya, atau centang **Hapus**. Entri yang tampak ganda diberi tanda `⚠ mirip #ID`. Total pendapatan dihitung ulang otomatis, dan siapa serta kapan mengoreksi tercatat di kolom `Diubah_Oleh` dan `Waktu_Ubah`. Penghapusan butuh kotak konfirmasi dan tidak bisa dibatalkan.
- Penilaian kepuasan oleh petugas kini opsional dan disarankan dikosongkan; penilaian sebaiknya datang dari pengunjung lewat survei QR.

**Pengaturan > 🎯 Tarif & Target** (hanya Admin Desa)
- Isi tarif resmi per kategori, target pendapatan bulanan, alamat aplikasi (URL setelah di-deploy), dan **Tautan Google Form review**. **Tarif bawaan di kode hanyalah contoh**; ganti dengan tarif resmi desa sebelum dipakai.
- Tautan Google Form divalidasi (harus diawali `http://` atau `https://`, tanpa spasi atau tanda kutip), disimpan permanen bersama pengaturan lain (database, atau `pengaturan_desa.json` bila database belum diatur), dan otomatis menjadi isian awal pembuat QR opsi *Google Form Review*. Kosongkan kolomnya untuk menghapus tautan. Akun non-Admin hanya bisa melihatnya.
- Alamat aplikasi juga bisa diisi lewat `APP_URL = "https://..."` di secrets.

**Survei kepuasan mandiri via QR**
- Pembuat QR ada di Dashboard > tab **⭐ Survei Kepuasan**, dan juga di expander **🖨️ Buat QR Code survei kepuasan** pada layar "Belum ada data", jadi QR bisa dicetak sebelum ada data kunjungan. Pilih **Jenis tautan QR**:
  - **Google Form Review**: tempel tautan form (misalnya `https://forms.gle/...`). Tautan dipakai apa adanya (path dan parameter tidak diubah, tidak ada `/?survei=1`). Harus diawali `http://` atau `https://`. Hasilnya pratinjau QR, unduhan QR, dan poster PNG siap cetak. Jawaban tersimpan di Google Form/Sheets Anda, bukan di database aplikasi, dan tidak masuk ke dashboard. Admin dapat menyimpan tautan ini permanen di Pengaturan > Tarif & Target; kolom di sini terisi otomatis dengan tautan tersimpan, dan boleh ditimpa untuk sesi itu saja tanpa mengubah yang tersimpan.
  - **Survei Bawaan Aplikasi**: isi alamat aplikasi, lalu unduh poster QR. QR membuka `alamat-aplikasi/?survei=1`: halaman publik tanpa login (tanpa sidebar), berisi bintang 1 sampai 5, kategori opsional, dan ulasan maksimal 300 karakter. Jawaban masuk ke tabel `survei_kepuasan` dan tampil di dashboard.
- Halaman publik hanya menyimpan jawaban dan tidak menampilkan data apa pun dari desa. Tautan di ulasan dibuang otomatis. Pembatasan spam sederhana: jeda 20 detik per perangkat dan maksimal 20 kiriman per menit untuk seluruh pengunjung. Ini pembatas ringan, bukan pembatas per alamat IP.

**Laporan bulanan siap cetak**
- Laporan Ringkas > **🖨️ Rekap bulanan siap cetak**: pilih bulan, lalu unduh **PDF** (ringkasan angka, perbandingan bulan lalu, target, insight, grafik harian, tabel kategori/saluran/kota, rekomendasi, kolom tanda tangan Kepala Desa dan Pengelola) atau **Excel**.

**Kecepatan**
- Pembacaan tabel dari database di-cache 60 detik (`@st.cache_data(ttl=60)`) dan cache dibersihkan otomatis setiap kali data disimpan, diedit, atau dihapus. Perpindahan menu tidak mengambil data ulang dari Supabase setiap klik. Perubahan yang dibuat langsung di dashboard Supabase (di luar aplikasi) muncul paling lambat 60 detik kemudian.

## 6. Menyimpan data input petugas di database (PostgreSQL / Supabase)

Tanpa pengaturan apa pun aplikasi memakai file CSV lokal. Agar data tersimpan permanen dan konsisten untuk banyak petugas:

1. Buat proyek di Supabase. Di dashboard proyek klik **Connect**, salin connection string PostgreSQL, lalu ganti `[YOUR-PASSWORD]` dengan kata sandi database.
2. Buat file `.streamlit/secrets.toml` (lihat `secrets.toml.example`) berisi satu baris:
   `DATABASE_URL = "postgresql://...:5432/postgres?sslmode=require"`
   Kata sandi berkarakter khusus harus diubah ke kode persen (`@` menjadi `%40`, `#` menjadi `%23`, `/` menjadi `%2F`, `:` menjadi `%3A`).
   Bila file `secrets.toml` sudah ada, cukup tambahkan baris itu. Jangan menaruh URL di `app.py` dan jangan mengunggah file ini ke GitHub (sudah tercatat di `.gitignore`).
3. `pip install -r requirements.txt`, lalu jalankan ulang aplikasi (`Ctrl + C`, `streamlit run app.py`). Cache koneksi hanya dibaca saat aplikasi dimulai.
4. Tiga tabel dibuat otomatis pada koneksi pertama: `kunjungan_petugas`, `survei_kepuasan`, dan `pengaturan_desa` (semuanya dengan RLS aktif). Bila ingin membuatnya sendiri, tempel isi `skema_supabase.sql` di Supabase **SQL Editor** (aman dijalankan berulang). Bila akun database tidak boleh membuat tabel tambahan, penyimpanan kunjungan tetap jalan dan fitur survei/pengaturan memakai file lokal (`data_survei.csv`, `pengaturan_desa.json`).
5. Cek di **Pengaturan > Kelola Data**: harus muncul kotak hijau "Terhubung ke database PostgreSQL". Di halaman **Input Data Pengunjung** muncul tulisan "🟢 Penyimpanan: database PostgreSQL (permanen)".
6. Bila sebelumnya sudah ada `data_input_petugas.csv`, `data_survei.csv`, atau `pengaturan_desa.json`, isinya dikirim **otomatis** ke database begitu aplikasi dibuka dan database terhubung (tanpa duplikat), lalu CSV diarsipkan. Bila pengiriman gagal, alasannya tampil di Kelola Data dan tombol **Kirim sekarang** mengulangnya; aplikasi juga mencoba lagi sendiri setiap 2 menit.

Cara kerja cadangan: bila `DATABASE_URL` belum diatur atau database sedang tidak bisa dipakai (internet putus, kata sandi salah), aplikasi tidak berhenti. Entri baru disimpan ke `data_input_petugas.csv` dan layar menampilkan peringatan beserta penyebabnya. Koneksi dicoba lagi otomatis tiap 30 detik. Data CSV tetap ikut tampil di semua menu, dan dikirim otomatis ke database setelah koneksi pulih.

Pengaturan (tarif, target, alamat aplikasi, tautan Google Form) mengikuti pola yang sama: saat database putus, nilai terakhir yang berhasil dibaca tetap dipakai (tautan dan tarif tidak mendadak kosong), dan pengaturan yang Anda simpan saat database putus ditulis ke `pengaturan_desa.json` lalu dikirim otomatis begitu database tersambung. Yang terbaru menang, jadi nilai lama di database tidak menimpa simpanan yang lebih baru.

Mengganti `DATABASE_URL` (misalnya kata sandi baru) langsung dicoba lagi pada tampilan berikutnya, tanpa menunggu jeda 30 detik. Bila Anda mengedit `secrets.toml` di komputer dan layar masih menampilkan galat lama, muat ulang halaman; bila tetap sama, hentikan aplikasi (`Ctrl + C`) lalu jalankan lagi.

Catatan Supabase:
- Per dokumentasi Supabase, koneksi langsung (`db.<ref>.supabase.co`) memakai IPv6 pada paket gratis, sedangkan *session pooler* (`...pooler.supabase.com:5432`, pengguna `postgres.<ref>`) mendukung IPv4. Bila muncul `Network is unreachable` atau layanan hosting Anda hanya IPv4, pakai string *session pooler* dari menu Connect.
- Tabel baru otomatis diaktifkan Row Level Security tanpa policy, sehingga tidak terbuka lewat REST API proyek. Aplikasi mengakses tabel lewat koneksi database langsung dengan peran `postgres`, yang tidak terkena RLS. Bila Anda memakai peran lain, pastikan perannya pemilik tabel atau punya hak akses.
- Data historis desa dari Excel/CSV yang diunggah (atau ditaruh di `data_masuk/`) tersimpan di tabel yang sama dengan entri petugas dan tampil di dashboard bersama-sama (bagian 5B).

## 7. Menayangkan online (Streamlit Community Cloud, gratis)

1. Buat repositori GitHub (disarankan **private**), lalu unggah `app.py`, `dokumen.py`, `requirements.txt`, dan folder `.streamlit` serta `static` (tanpa `secrets.toml`; pastikan `git status` tidak menampilkannya). `buat_sandi.py`, `SERAH_TERIMA.md`, dan `contoh/` boleh ikut.
2. Buka `https://share.streamlit.io`, masuk dengan akun GitHub, pilih **Create app**.
3. Pilih repositori dan cabang, isi **Main file path** dengan `app.py`, lalu **Deploy**.
4. Buka **Advanced settings > Secrets** (atau **Settings > Secrets** pada aplikasi yang sudah jalan), lalu tempel isi `secrets.toml` Anda: baris `DATABASE_URL = "..."` dan bagian `[AKUN.xxx]` (bagian 3). Opsional: tambahkan `APP_URL = "https://nama-aplikasi.streamlit.app"` agar QR survei langsung terisi.
5. Setelah beberapa menit aplikasi mendapat alamat web yang bisa dibagikan. Masukkan alamat itu di Pengaturan > Tarif & Target, lalu cetak poster QR survei.

Catatan penting sebelum dipakai petugas desa:
- Penyimpanan file di layanan gratis bersifat sementara. Tanpa `DATABASE_URL`, `data_input_petugas.csv` bisa hilang saat aplikasi restart. Untuk pemakaian nyata, isi `DATABASE_URL` (bagian 6). Database di laptop Anda tidak bisa dijangkau dari layanan online, gunakan database yang punya alamat internet seperti Supabase.
- Tidak ada kata sandi di kode, jadi repositori aman dari sisi itu, tetapi `secrets.toml` tetap tidak boleh ikut ke GitHub. Ikuti daftar lengkapnya di `SERAH_TERIMA.md`.

## 7B. Dipasang di ponsel: layar utama atau APK

Tampilan web tidak berubah. Ada dua cara tambahan untuk membukanya seperti aplikasi:

1. **Layar utama (tanpa APK).** Buka alamat aplikasi di Chrome Android, ketuk menu titik tiga, pilih *Instal aplikasi* atau *Tambahkan ke layar utama*. Ikon dan nama berasal dari `static/manifest.json` (diaktifkan oleh `enableStaticServing` di `.streamlit/config.toml`). Di iPhone: Safari, Bagikan, *Tambahkan ke Layar Utama*.
2. **APK Android.** Folder `android/` berisi pembungkus WebView. Di GitHub: *Actions > Bangun APK Android > Run workflow*, isi alamat aplikasi (`https://...streamlit.app`), lalu unduh `app-debug.apk` dari hasilnya. Detail, syarat (aplikasi Streamlit harus berstatus *Public*), dan batasan ada di `android/README.md`.

APK dan layar utama sama-sama hanya membuka aplikasi web ini, jadi butuh internet dan pembaruan kode otomatis tampil tanpa membuat APK baru.

## 7A. Mengelola akun lewat Secrets (cara lama)

> Cara yang disarankan adalah **Pengaturan > Akun** di dalam aplikasi (bagian 3). Bagian ini hanya berlaku untuk akun yang ditulis di Secrets.

Tidak ada lagi bagian `[PASSWORDS]` maupun akun bawaan di kode; semua akun memakai `[AKUN.username]` (bagian 3).

- Letakkan baris biasa (`DATABASE_URL`, `APP_URL`, `FITUR_SIMULASI`) **di atas** semua bagian `[AKUN...]`. Di TOML, semua baris setelah judul tabel ikut menjadi isi tabel itu.
- Menambah petugas: jalankan `python buat_sandi.py` lalu tambahkan blok barunya. Mencabut akses: hapus bloknya dan simpan.
- Jangan menyalin hash atau Secrets ke chat, email, atau GitHub.

## 8. Pemecahan masalah

| Gejala | Penyelesaian |
|--------|--------------|
| `streamlit` is not recognized | Jalankan `python -m streamlit run app.py`, atau aktifkan lagi `.venv` |
| `ModuleNotFoundError` | Jalankan `pip install -r requirements.txt` di terminal yang `.venv`-nya aktif |
| Warna tema tidak muncul | Pastikan `.streamlit/config.toml` berada di samping `app.py`, lalu jalankan ulang |
| Port 8501 dipakai | `streamlit run app.py --server.port 8502` |
| File unggahan ditolak | Cek nama kolom wajib (bagian 5). Pesan galat tampil di panel Sumber Data & Filter pada Analytics Dashboard |
| Unggahan hanya "pratinjau sesi" | Kotak **Simpan permanen ...** di panel unggah tidak dicentang, atau penyimpanan gagal (alasannya tampil di panel). Tekan **Simpan unggahan ini secara permanen** setelah masalahnya teratasi |
| Data dari berkas tidak masuk semua | Lihat catatan di bawah panel unggah: baris dengan jumlah 0, harga negatif, atau tanggal tidak terbaca dilewati. Tanggal gaya Amerika (bulan/hari/tahun) dibaca sebagai hari/bulan/tahun, jadi tulis ulang sebagai `2026-01-15` |
| Data simulasi muncul di dashboard asli | Berkas simulasi pernah diunggah atau diimpor. Hapus di Pengaturan > Kelola Data > Riwayat impor berkas (hanya Admin Desa). Aplikasi tidak mengimpor `contoh/sample_desa_wisata.xlsx` sendiri |
| Pasang di layar utama tidak muncul di Chrome | Folder `static/` belum ikut ter-deploy, atau `enableStaticServing = true` hilang dari `.streamlit/config.toml` | Pastikan keduanya ada di GitHub, deploy ulang, buka lewat HTTPS. Pintasan biasa (*Tambahkan ke layar utama*) tetap bisa dipakai |
| Data contoh hilang | Hanya untuk uji coba: jalankan `python contoh/generate_data.py` |
| Tiba-tiba kembali ke halaman login | Sesi berakhir karena 30 menit tanpa aktivitas. Masuk lagi |
| Judul memakai font biasa | Font Playfair Display dimuat dari internet. Tanpa internet aplikasi memakai Georgia |
| Tautan Google Form di Analytics > Survei Kepuasan kosong atau berbeda dari yang disimpan | Kotak itu otomatis memakai nilai tersimpan di Pengaturan > Tarif & Target dan ikut berubah bila nilainya diubah. Keterangan di bawah kotak menunjukkan apakah isinya sama dengan yang tersimpan. Bila tetap kosong, cek di Kelola Data apakah database terhubung |
| Kotak "Database belum diatur" padahal `secrets.toml` sudah diisi | Pastikan file ada di `.streamlit/secrets.toml` (bukan `.example`), namanya persis `DATABASE_URL`, lalu jalankan ulang aplikasi |
| `password authentication failed` | Kata sandi di `DATABASE_URL` tidak sama dengan kata sandi database saat ini. Salin ulang string dari Supabase > **Connect** (kata sandi hanya tampil sampai halaman dimuat ulang) atau atur ulang di Database settings > Reset database password, lalu perbarui `secrets.toml` (atau Secrets di Streamlit Cloud). Setelah mengatur ulang, kata sandi lama tidak berlaku lagi |
| `Network is unreachable` atau `could not translate host name` | Pakai string *session pooler* dari menu Connect (lihat catatan Supabase di bagian 6) |
| `Tenant or user not found` | Pada string pooler, nama pengguna harus `postgres.<project-ref>`, bukan hanya `postgres` |
| `Could not parse SQLAlchemy URL` | Format URL salah, atau kata sandi berkarakter khusus belum diubah ke kode persen |
| `ModuleNotFoundError: psycopg2` | Jalankan `pip install -r requirements.txt` di `.venv` yang aktif |
| Semua menu menampilkan "belum ada data" | Itu perilaku bawaan: belum ada data asli. Isi lewat Input Data atau unggah Excel/CSV. (Untuk presentasi: `FITUR_SIMULASI = true` di Secrets menampilkan sakelar Mode Simulasi) |
| Halaman login menampilkan layar "Buat akun Admin Desa pertama" | Memang belum ada akun. Isi formulirnya (online: butuh `KODE_SETUP` di Secrets). Lihat bagian 3 |
| Peta asal pengunjung kosong | Peta dasar dimuat dari internet; cek koneksi. Peringkat kota dan tabel di bawah peta tetap tampil. Pastikan juga `plotly>=5.24` |
| Login gagal padahal kata sandi benar | Username harus huruf kecil persis seperti nama bagian `[AKUN.xxx]`, dan bagian itu harus berada di bawah baris `DATABASE_URL`. Setelah 5 kali salah, username dikunci 60 detik. Hash harus utuh satu baris (`pbkdf2_sha256$...$...$...`) |
| QR/struk/PDF tidak muncul atau ada pesan pustaka belum terpasang | Buka **Pengaturan > Tentang Aplikasi > Pemeriksa pustaka**: tabel itu menunjukkan pustaka apa yang belum terpasang di Python yang menjalankan aplikasi, lengkap dengan perintah `pip` yang memakai Python yang sama. Biasanya pustaka terpasang di Python lain. Setelah memasang, hentikan Streamlit (Ctrl+C), jalankan ulang, lalu muat ulang halaman. QR tetap dibuat selama `segno` ada, walau `dokumen.py` bermasalah |
| Jam atau tanggal tercatat selisih beberapa jam | Seluruh pencatatan waktu memakai WIB (Asia/Jakarta) lewat `sekarang_wib()` dan `hari_ini_wib()` di `app.py`, apa pun zona waktu server. Bila muncul `ZoneInfoNotFoundError` pada instalasi lama, jalankan `pip install tzdata` (sudah ada di `requirements.txt`) |
| QR survei tidak bisa dibuat | Untuk survei bawaan, isi alamat aplikasi berbentuk `https://nama-aplikasi.streamlit.app` (Pengaturan > Tarif & Target). Untuk Google Form, tautan harus diawali `http://` atau `https://`, tanpa spasi |
| Kelola entri tidak muncul tabel | Hanya peran Admin Desa, dan hanya untuk entri yang ada di database. Entri di CSV lokal dikirim otomatis begitu database terhubung (tombol **Kirim sekarang** di Pengaturan > Kelola Data mengulangnya) |

## 9. Kaitan dengan CRISP-DM

| Fase | Wujud di aplikasi |
|------|-------------------|
| Business Understanding | Beranda dan proposal MSIB |
| Data Understanding | Menu Eksplorasi Data: Kualitas Data, Sebaran |
| Data Preparation | Fungsi `bersihkan()` dan validasi form Input Data |
| Modeling | Mesin rekomendasi berbasis aturan dan simulasi anggaran |
| Evaluation | Pembacaan hasil bersama mitra dengan data nyata (tahap lanjutan) |
| Deployment | Aplikasi Streamlit dan Laporan Ringkas yang bisa diunduh |

## 10. Batasan

- Data di folder `contoh/` adalah simulasi. Rekomendasi baru bermakna dengan data nyata mitra.
- Belum ada data okupansi homestay dan paket wisata, jadi saran kapasitas memakai beban kunjungan harian.
- Pola yang terlihat adalah korelasi, bukan bukti sebab-akibat.
- Database menyimpan data input petugas, hasil impor Excel/CSV, survei, dan pengaturan. Data historis dari Excel/CSV yang diunggah ikut tersimpan permanen bila database terhubung.
- Tarif bawaan dan target bulanan adalah nilai contoh sampai Admin Desa menyimpan nilai resminya.
- Kode QR pada struk adalah kode referensi teks (nomor, tanggal, jumlah, total), belum ada layanan verifikasi online.
- Survei publik hanya dilindungi pembatas laju sederhana dan tanpa login; hasilnya bisa dimanipulasi oleh orang yang sengaja membanjiri jawaban. Jangan jadikan rating survei satu-satunya dasar keputusan.
- Koordinat kota di peta adalah perkiraan titik pusat kota; lokasi desa juga perkiraan.
- Peran hanya dua tingkat: `Admin Desa` (penuh) dan peran lain (melihat dan menginput). Belum ada peran khusus lihat-saja. Pembatas percobaan login disimpan di memori server dan hilang saat aplikasi restart.
