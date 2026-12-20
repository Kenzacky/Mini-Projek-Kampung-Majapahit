# APK Android (pembungkus aplikasi web)

Folder ini berisi proyek Android kecil yang membuka aplikasi web Streamlit layar penuh, lengkap dengan ikon, layar pembuka, unggah berkas (impor Excel/CSV), unduhan (PDF/Excel/CSV), dan layar "tidak ada koneksi". **Semua tampilan dan data tetap berasal dari aplikasi web**, jadi pembaruan kode di GitHub otomatis tampil di APK tanpa membuat APK baru. Aplikasi tetap membutuhkan internet.

Tidak ada Kotlin dan tidak ada pustaka tambahan; satu berkas Java (`MainActivity.java`). Syarat ponsel: Android 10 ke atas.

## Cara 1: dibangun otomatis di GitHub (disarankan, tanpa memasang Android Studio)

Syarat: aplikasi web sudah online dan punya alamat `https://...streamlit.app`, dan di Streamlit Community Cloud pengaturan *Share* aplikasi diset **Public** (aplikasi sudah punya login sendiri; bila dibuat privat, pengguna diminta masuk lewat Google/GitHub, dan itu ditolak di dalam WebView).

1. Di repositori GitHub buka tab **Actions**, pilih **Bangun APK Android**, klik **Run workflow**.
2. Isi **app_url** dengan alamat aplikasi, mis. `https://nama-aplikasi-anda.streamlit.app`, lalu jalankan.
3. Tunggu sekitar 5 sampai 10 menit sampai hijau. Buka proses yang selesai, lalu unduh **bejijong-dashboard-apk** di bagian *Artifacts* (berupa zip berisi `app-debug.apk`).
4. Kirim `app-debug.apk` ke ponsel (WhatsApp, kabel, atau Drive), buka, dan izinkan *pasang dari sumber ini* bila diminta.

Artifact hanya terlihat oleh anggota repositori dan disimpan 30 hari. Jalankan lagi workflow bila alamat aplikasi berubah.

## Cara 2: dibangun di komputer (Android Studio)

1. Pasang Android Studio, lalu **Open** folder `android/` ini dan tunggu sinkronisasi Gradle.
2. Tulis alamat aplikasi di `gradle.properties` (hapus tanda `#` pada baris `appUrl=`) atau jalankan dari terminal Android Studio:
   ```bash
   gradle assembleDebug -PappUrl=https://nama-aplikasi-anda.streamlit.app
   ```
3. Hasilnya ada di `app/build/outputs/apk/debug/app-debug.apk`.

Tanpa alamat yang benar build sengaja gagal dengan pesan jelas, supaya tidak ada APK yang menuju alamat kosong.

## Tentang berkas APK-nya

- Ini APK **debug** (ditandatangani kunci debug otomatis). Cukup untuk dipasang langsung di ponsel petugas dan untuk demo.
- Untuk Google Play diperlukan APK/AAB **rilis** dengan kunci tanda tangan milik desa. Itu tidak disiapkan di sini. Simpan kunci di tempat aman dan **jangan** commit berkas `.jks` atau `.keystore` (sudah diabaikan `.gitignore`).
- Mengganti nama atau ikon: `app/src/main/res/values/strings.xml` dan `app/src/main/res/drawable/ic_foreground.xml`.
- APK menambahkan `BejijongApp/1.0` ke User-Agent. Aplikasi web memakainya untuk mengenali bahwa ia dibuka dari APK (Pengaturan > Tentang Aplikasi > Pasang di ponsel).

## Perilaku yang perlu diketahui

- Tautan ke alamat aplikasi dan layanan Streamlit dibuka di dalam APK; tautan lain (WhatsApp, Google Form, peta, telepon) dibuka di aplikasi lain.
- Tombol **Unduh** menyimpan berkas ke folder *Download* dan menampilkan notifikasi. Unduhan berbentuk `blob:` tidak didukung; bila ada, buka aplikasi lewat Chrome.
- Aplikasi gratis Streamlit tidur setelah sekitar 12 jam tanpa kunjungan. Pembukaan pertama setelah itu bisa butuh sekitar satu menit.
- Tombol kembali: kembali satu halaman bila ada, atau tekan dua kali untuk keluar.
