"""
app.py
======
Sistem Informasi & Interactive Data Analytics Dashboard
Desa Wisata Kampung Majapahit Bejijong (versi 1.0)
Mitra: LP3SDM Sanggar Bhagaskara | Proyek MSIB, D4 Manajemen Informatika UNESA

Cara menjalankan:
    pip install -r requirements.txt
    python generate_data.py          # membuat contoh/sample_desa_wisata.xlsx (hanya untuk uji coba/presentasi)
    streamlit run app.py

Penyimpanan data input petugas (opsional, disarankan):
    Isi DATABASE_URL di .streamlit/secrets.toml (lihat secrets.toml.example) agar data tersimpan permanen
    di PostgreSQL/Supabase. Bila belum diisi atau database tidak terjangkau, otomatis memakai file CSV lokal.

Fitur utama (ringkas): KPI tren bulan ini vs bulan lalu, target + proyeksi, insight otomatis, peta asal kota, tarif otomatis
dan struk bernomor ID di loket, edit/hapus entri oleh admin, survei kepuasan publik via QR (?survei=1), Mode Simulasi
Presentasi terpisah dari data asli, dan laporan bulanan PDF/Excel. Modul pendukung (QR, struk, PDF) ada di dokumen.py.

Akun login: tidak ada akun atau kata sandi bawaan. Admin Desa pertama dibuat lewat layar setup di halaman login
(dikunci KODE_SETUP di secrets); akun lain dikelola di Pengaturan > Akun dan disimpan sebagai hash di database.
Cara lama tetap didukung: bagian [AKUN.<username>] di st.secrets (hash dibuat dengan: python buat_sandi.py).

Arsitektur singkat:
    1. KONFIGURASI   : konstanta, tema warna, pengaturan keamanan
    2. TEMA (CSS)    : tampilan Majapahit Heritage ala aplikasi SaaS
    3. DATA          : baca, bersihkan, fallback, penyimpanan input petugas
    4. AUTENTIKASI   : login berbasis st.session_state
    5. ANALITIK      : fungsi hitung bersama (per bulan, per saluran, rekomendasi, narasi)
    6. HALAMAN       : 7 menu (lihat dict MENU di bawah)
    7. MAIN          : router yang memilih halaman sesuai status login dan menu,
                       plus tombol pindah menu di bagian bawah setiap halaman

Tujuh menu sidebar didefinisikan di dict MENU (bagian 1).
"""

from __future__ import annotations

import base64
import binascii
import calendar
import functools
import hashlib
import hmac
import importlib.util
import re
import io
import json
import os
import sys
import threading
import time
import warnings
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from html import escape
from importlib import metadata as _metadata
from pathlib import Path
from urllib.parse import unquote, urlsplit
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import plotly.io as pio
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    from sqlalchemy import create_engine, text as sql_text
except ImportError:   # library belum terpasang: aplikasi tetap jalan dengan penyimpanan CSV lokal
    create_engine = sql_text = None
GALAT_DOKUMEN = GALAT_SEGNO = ""   # alasan gagal muat, ditampilkan di aplikasi agar mudah ditelusuri
try:
    import dokumen   # QR, struk PNG, poster QR, dan laporan PDF (butuh segno, Pillow, dan fpdf2; yang tidak ada fiturnya disembunyikan)
except Exception as _galat:   # noqa: BLE001 - ImportError maupun galat lain di dokumen.py jangan sampai menjatuhkan aplikasi
    dokumen = None
    GALAT_DOKUMEN = f"{type(_galat).__name__}: {_galat}"
try:
    import segno as _segno_langsung   # cadangan: QR tetap dibuat langsung bila dokumen.py bermasalah tetapi segno ada
except Exception as _galat:   # noqa: BLE001
    _segno_langsung = None
    GALAT_SEGNO = f"{type(_galat).__name__}: {_galat}"

# ============================================================================
# 1. KONFIGURASI
# ============================================================================
st.set_page_config(
    page_title="Sistem Informasi & Analytics Desa Wisata Kampung Majapahit Bejijong",
    page_icon="🏛️",
    layout="wide",
    menu_items={"About": "Sistem Informasi & Analytics Desa Wisata Kampung Majapahit Bejijong. "
                         "Proyek MSIB D4 Manajemen Informatika UNESA bersama LP3SDM Sanggar Bhagaskara."},
)

# Palet "Majapahit Heritage"
TERAKOTA = "#8B3A2B"   # warna utama: bata Majapahit
EMAS = "#D4AF37"       # aksen: emas kerajaan
KAYU = "#6E473B"       # aksen: cokelat kayu hangat
KREM = "#FAF8F5"       # latar: krem terang
BATA_MUDA = "#C97B5A"   # terakota yang dilembutkan (seri ke-4)
EMAS_PUCAT = "#E6CD7E"  # emas yang dilembutkan (seri ke-5)
COKELAT_TUA = "#3B2620"  # cokelat paling gelap (seri ke-6)
NETRAL_HANGAT = "#CDBBA7"  # abu-cokelat hangat untuk status "netral" (pengganti abu dingin)
# Seluruh grafik hanya memakai keluarga warna ini: terakota, emas, cokelat. Tidak ada biru/hijau bawaan Plotly.
WARNA_GRAFIK = [TERAKOTA, EMAS, KAYU, BATA_MUDA, EMAS_PUCAT, COKELAT_TUA]

# Zona waktu WIB (Asia/Jakarta, UTC+7). Server cloud biasanya berjalan di UTC, jadi seluruh pencatatan waktu, validasi tanggal,
# dan filter bulan berjalan memakai helper di bawah, bukan datetime.now() / date.today() / pd.Timestamp.today().
# Hasilnya datetime naive (tanpa tzinfo) supaya cocok dengan kolom TIMESTAMP tanpa zona di database dan file CSV.
try:
    ZONA_WIB = ZoneInfo("Asia/Jakarta")
except Exception:   # noqa: BLE001 - data zona waktu tidak ada (mis. Windows tanpa paket tzdata); WIB tanpa DST, jadi UTC+7 tetap tepat
    ZONA_WIB = timezone(timedelta(hours=7), "WIB")


def sekarang_wib() -> datetime:
    """Tanggal dan jam saat ini di WIB, sebagai datetime naive (tanpa tzinfo)."""
    return datetime.now(ZONA_WIB).replace(tzinfo=None)


def hari_ini_wib() -> date:
    """Tanggal hari ini di WIB."""
    return sekarang_wib().date()


def hari_ini_ts() -> pd.Timestamp:
    """Hari ini di WIB sebagai pd.Timestamp tengah malam, untuk dibandingkan dengan kolom tanggal DataFrame."""
    return pd.Timestamp(sekarang_wib()).normalize()


BASE_DIR = Path(__file__).resolve().parent
FILE_SAMPEL = BASE_DIR / "contoh" / "sample_desa_wisata.xlsx"   # data SIMULASI: hanya untuk uji coba/presentasi, bukan data desa
FILE_INPUT = BASE_DIR / "data_input_petugas.csv"   # cadangan lokal bila DATABASE_URL belum diatur / database tidak terjangkau
TABEL_PETUGAS = "kunjungan_petugas"                # tabel PostgreSQL (Supabase) untuk data input petugas
JEDA_ULANG_DB = 30                                 # detik: setelah koneksi gagal, database tidak dicoba lagi selama ini
TTL_CACHE_DB = 60                                  # detik: hasil baca database disimpan agar pindah menu terasa instan
FILE_SURVEI = BASE_DIR / "data_survei.csv"         # cadangan lokal survei kepuasan
FILE_PENGATURAN = BASE_DIR / "pengaturan_desa.json"   # cadangan lokal tarif, target, dan alamat aplikasi
TABEL_SURVEI = "survei_kepuasan"
TABEL_PENGATURAN = "pengaturan_desa"
FOLDER_MASUK = BASE_DIR / "data_masuk"             # taruh Excel/CSV di folder ini: otomatis masuk database saat aplikasi dibuka
AWALAN_IMPOR = "impor:"                            # penanda baris hasil impor berkas di kolom Dicatat_Oleh ("impor:nama_berkas.xlsx")
IMPOR_OTOMATIS_BERKAS = True                       # False: isi data_masuk/ tidak diimpor otomatis
IMPOR_SAMPEL_OTOMATIS = False                      # True hanya untuk uji coba: ikut mengimpor contoh/sample_desa_wisata.xlsx (data simulasi!) ke database
EKSTENSI_DATA = (".xlsx", ".xlsm", ".xls", ".csv", ".tsv", ".txt", ".json")   # format berkas data yang dibaca
MAKS_BARIS_IMPOR = 200_000                         # batas baris per berkas
JEDA_SINKRON = 120                                 # detik: setelah impor atau sinkron gagal, dicoba lagi selama ini
KUNCI_IMPOR = "impor_berkas"                       # kunci di tabel pengaturan_desa: berkas bawaan proyek yang sudah diimpor
FILE_IMPOR_LOKAL = BASE_DIR / "impor_tercatat.json"   # penanda yang sama untuk mode tanpa database: {nama berkas: sha256}

KOLOM_WAJIB = [
    "Tanggal", "Kategori_Pengunjung", "Saluran_Pemasaran", "Asal_Kota",
    "Jumlah_Pengunjung", "Harga_Tiket_Per_Orang", "Total_Pendapatan", "Tingkat_Kepuasan",
]
KOLOM_LENGKAP = KOLOM_WAJIB + ["Dicatat_Oleh", "Waktu_Input"]   # persis sama dengan kunci dict `baris` di halaman_input()

# Label baca (tanpa garis bawah) untuk nama kolom internal. HANYA dipakai untuk tampilan layar (tabel dan grafik);
# database, CSV, dan ekspor Excel tetap memakai nama kolom asli di KOLOM_WAJIB / KOLOM_LENGKAP.
LABEL_KOLOM = {
    "Tanggal": "Tanggal",
    "Kategori_Pengunjung": "Kategori Pengunjung",
    "Saluran_Pemasaran": "Saluran Pemasaran",
    "Asal_Kota": "Asal Kota",
    "Jumlah_Pengunjung": "Jumlah Pengunjung",
    "Harga_Tiket_Per_Orang": "Harga Tiket / Orang",
    "Total_Pendapatan": "Total Pendapatan",
    "Tingkat_Kepuasan": "Tingkat Kepuasan",
    "Dicatat_Oleh": "Dicatat Oleh",
    "Waktu_Input": "Waktu Input",
}
LABEL_GRAFIK = {**LABEL_KOLOM, "Rata_per_Hari": "Rata-rata per Hari", "Alokasi_Rp": "Alokasi (Rp)"}   # argumen labels= pada plotly express


def _kunci_kolom(nama) -> str:
    """Bentuk pembanding nama kolom: huruf kecil, garis bawah dan spasi berulang jadi satu spasi, ' / ' dibakukan."""
    teks = re.sub(r"\s*/\s*", " / ", str(nama).replace("_", " "))
    return re.sub(r"\s+", " ", teks).strip().lower()


# Header file unggahan yang diterima: nama asli ber-underscore ("Asal_Kota") maupun label baca ("Asal Kota"),
# tanpa membedakan huruf besar-kecil. Contoh lain yang cocok: "Harga Tiket Per Orang", "harga tiket / orang".
PETA_KOLOM = {}
for _asli in KOLOM_LENGKAP:
    for _alias in (_asli, LABEL_KOLOM[_asli]):
        PETA_KOLOM[_kunci_kolom(_alias)] = _asli

PILIHAN_KATEGORI = ["Wisatawan Lokal", "Wisatawan Mancanegara", "Rombongan Edukasi/Sekolah", "Peneliti/Akademisi"]
PILIHAN_SALURAN = ["Instagram", "TikTok", "Website Resmi", "Walk-in / Langsung", "Brosur / Event", "Travel Agent"]
KOTA_DATA_CONTOH = ["Surabaya", "Mojokerto", "Malang", "Sidoarjo", "Jakarta", "Yogyakarta"]   # hanya untuk data contoh buatan (data_contoh)

# Akun login TIDAK ditulis di kode. Daftarnya dibaca dari st.secrets (lokal: .streamlit/secrets.toml, online: App settings > Secrets):
#   [AKUN.admin]
#   nama       = "Nama Admin"
#   peran      = "Admin Desa"            # hanya peran persis "Admin Desa" yang punya hak admin; peran lain = petugas (lihat & input)
#   sandi_hash = "pbkdf2_sha256$..."     # buat dengan: python buat_sandi.py   (alternatif: sandi = "teks biasa")
# Tanpa akun di secrets maupun database, halaman login menampilkan layar setup untuk membuat Admin Desa pertama.
ITERASI_SANDI = 600_000    # PBKDF2-HMAC-SHA256 (rekomendasi OWASP)
AWALAN_HASH = "pbkdf2_sha256"
PERAN_PETUGAS = "Petugas"  # peran bawaan akun yang tidak menyebut peran
BATAS_GAGAL_LOGIN = 5      # setelah 5 kali salah untuk satu username, login username itu dikunci sementara (berlaku di semua sesi)
DURASI_KUNCI_DETIK = 60
JENDELA_GAGAL_DETIK = 600  # kegagalan yang lebih lama dari ini tidak dihitung lagi
DURASI_IDLE_MENIT = 30     # sesi ditutup otomatis bila tidak ada interaksi selama ini
MAKS_LOG = 60              # jumlah catatan aktivitas yang disimpan per sesi
VERSI_APLIKASI = "1.0"
PERAN_ADMIN = "Admin Desa"   # hanya peran ini yang boleh mengedit/menghapus entri serta mengubah tarif dan target
PERAN_LOKET = "Petugas Loket"
PILIHAN_PERAN = [PERAN_LOKET, PERAN_ADMIN]
AWALAN_KUNCI_AKUN = "akun:"                           # baris di tabel pengaturan_desa: kunci "akun:<username>", nilai JSON
FILE_AKUN = BASE_DIR / "akun_lokal.json"              # akun saat DATABASE_URL tidak diatur (uji coba di komputer sendiri)
MIN_SANDI = 10

# Tarif tiket CONTOH. Ganti sesuai tarif resmi desa lewat Pengaturan > Tarif & Target (tersimpan di database).
# Selama belum disimpan admin, aplikasi menandai tarif ini sebagai "belum diatur".
TARIF_BAWAAN = {
    "Wisatawan Lokal": 15_000,
    "Wisatawan Mancanegara": 25_000,
    "Rombongan Edukasi/Sekolah": 10_000,
    "Peneliti/Akademisi": 10_000,
}
MAKS_SURVEI_PER_MENIT = 20   # pembatas laju survei publik, dihitung gabungan semua pengunjung
JEDA_SURVEI_SESI = 20        # detik jeda antar kiriman survei dari satu perangkat/sesi
MAKS_ULASAN = 300            # panjang maksimal ulasan survei (karakter)

# Koordinat pusat kota untuk Peta Asal Pengunjung. Tambahkan kota lain di sini bila data desa memuatnya;
# kota yang ditambahkan otomatis ikut tersedia di pilihan "Asal kota" pada form Input Data Pengunjung (PILIHAN_KOTA).
KOORDINAT_KOTA = {
    "Surabaya": (-7.2575, 112.7521), "Sidoarjo": (-7.4478, 112.7183), "Gresik": (-7.1550, 112.6550),
    "Mojokerto": (-7.4704, 112.4401), "Jombang": (-7.5469, 112.2330), "Malang": (-7.9797, 112.6304),
    "Batu": (-7.8671, 112.5239), "Pasuruan": (-7.6453, 112.9075), "Probolinggo": (-7.7543, 113.2159),
    "Kediri": (-7.8480, 112.0178), "Blitar": (-8.0954, 112.1609), "Madiun": (-7.6298, 111.5239),
    "Lamongan": (-7.1167, 112.4167), "Tuban": (-6.8976, 112.0647), "Bojonegoro": (-7.1502, 111.8816),
    "Jember": (-8.1724, 113.7003), "Banyuwangi": (-8.2192, 114.3691),
    "Nganjuk": (-7.6051, 111.9037), "Tulungagung": (-8.0654, 111.9025), "Trenggalek": (-8.0500, 111.7167),
    "Ponorogo": (-7.8651, 111.4696), "Pacitan": (-8.1955, 111.1010), "Ngawi": (-7.4039, 111.4461),
    "Magetan": (-7.6431, 111.3553), "Lumajang": (-8.1335, 113.2246), "Bondowoso": (-7.9135, 113.8212),
    "Situbondo": (-7.7062, 114.0094), "Bangkalan": (-7.0450, 112.7340), "Sampang": (-7.1872, 113.2507),
    "Pamekasan": (-7.1568, 113.4825), "Sumenep": (-7.0167, 113.8667),
    "Semarang": (-6.9667, 110.4167),
    "Surakarta": (-7.5755, 110.8243), "Yogyakarta": (-7.7956, 110.3695), "Bandung": (-6.9175, 107.6191),
    "Jakarta": (-6.2088, 106.8456), "Denpasar": (-8.6705, 115.2126),
}
PILIHAN_KOTA = list(KOORDINAT_KOTA.keys()) + ["Mancanegara"]   # pilihan Asal_Kota di form input = semua kota yang punya koordinat di peta
KOORDINAT_DESA = (-7.5600, 112.3800)   # Trowulan, Mojokerto. Lokasi perkiraan Bejijong, sesuaikan bila perlu

# Urutan dict ini = urutan menu di sidebar. Kuncinya dipakai oleh tombol pindah menu.
MENU = {
    "beranda": "🏠 Beranda",
    "dashboard": "📊 Analytics Dashboard",
    "eda": "🔬 Eksplorasi Data (EDA)",
    "rekomendasi": "💡 Rekomendasi Strategis",
    "laporan": "📝 Laporan Ringkas",
    "input": "➕ Input Data Pengunjung",
    "pengaturan": "⚙️ Pengaturan & Logout",
}

# Nama hari dan bulan Indonesia ditulis manual agar tidak bergantung pada locale komputer
NAMA_HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
NAMA_BULAN = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
NAMA_BULAN_PENUH = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
                    "September", "Oktober", "November", "Desember"]
SKALA_PANAS = [[0.0, "#FBF3E8"], [0.5, EMAS], [1.0, TERAKOTA]]   # skala warna heatmap

# ============================================================================
# 2. TEMA (CSS KUSTOM)
# ============================================================================
CSS_UMUM = f"""
<style>
  /* Font: Plus Jakarta Sans untuk teks dan komponen antarmuka, Playfair Display (serif) untuk judul.
     Bila komputer offline, otomatis memakai Segoe UI/sistem dan Georgia. */
  @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&family=Playfair+Display:wght@600;700&display=swap');
  :root {{ --garis: #E8DFD6; --font-judul: 'Playfair Display', Georgia, 'Times New Roman', serif; }}  .stApp {{ background-color: {KREM}; }}
  #MainMenu, footer {{ visibility: hidden; }}  [data-testid="stAppDeployButton"], .stDeployButton {{ display: none; }}
  .block-container {{ padding-top: 1.6rem; max-width: 1280px; }}  h1, h2, h3 {{ color: {TERAKOTA}; letter-spacing: -0.01em; }}
  h2, h3 {{ font-family: var(--font-judul); }}  ::-webkit-scrollbar {{ width: 9px; height: 9px; }}
  ::-webkit-scrollbar-thumb {{ background: #D9CFC5; border-radius: 9px; }}
  @keyframes naik {{ from {{ opacity: 0; transform: translateY(10px); }} to {{ opacity: 1; transform: none; }} }}

  /* Banner header halaman: gradasi terakota, motif matahari Majapahit, dan garis bata di bawahnya */
  .banner {{ position: relative; overflow: hidden; animation: naik .5s ease both;
      background: linear-gradient(110deg, {TERAKOTA} 0%, #A04A37 55%, {KAYU} 100%);
      border-bottom: 5px solid {EMAS}; border-radius: var(--radius) var(--radius) 0 0; padding: 24px 32px 22px 32px; color: #FFF6EA; }}
  .banner::before {{ content: ""; position: absolute; inset: 0; pointer-events: none;
      background: radial-gradient(circle at 93% 30%, rgba(212,175,55,.55) 0 34px, transparent 35px),
                  repeating-radial-gradient(circle at 93% 30%, rgba(255,255,255,.09) 0 2px, transparent 2px 22px); }}
  .banner > * {{ position: relative; }}  .banner .atas {{ display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }}
  .banner small {{ color: {EMAS}; font-weight: 700; letter-spacing: .12em; text-transform: uppercase; }}
  .banner .tgl {{ background: rgba(255,255,255,.14); border-radius: 99px; padding: 2px 12px; font-size: .76rem; }}
  .banner h1 {{ color: #FFFFFF; font-family: var(--font-judul); font-size: 2.05rem; margin: 8px 0 4px 0; }}
  .banner p {{ color: #F1DED0; margin: 0; max-width: 70ch; }}
  .bata {{ height: 9px; margin-bottom: 22px; border-radius: 0 0 var(--radius) var(--radius); background-color: {KAYU};
      background-image: linear-gradient(90deg, transparent calc(100% - 2px), rgba(0,0,0,.35) 0),
                        linear-gradient(0deg, rgba(0,0,0,.35) 2px, transparent 0);
      background-size: 26px 100%, 100% 9px; }}

  /* Kartu KPI: ikon, label, nilai, dan pil perubahan terhadap periode sebelumnya */
  .kpi {{ position: relative; overflow: hidden; min-height: 132px; background: #FFFFFF; border: 1px solid var(--garis);
      border-radius: var(--radius); padding: 15px 18px 14px 22px; box-shadow: 0 8px 18px -14px rgba(110,71,59,.6);
      transition: transform .18s ease, box-shadow .18s ease; }}
  .kpi:hover {{ transform: translateY(-2px); box-shadow: 0 14px 24px -14px rgba(110,71,59,.65); }}
  .kpi::before {{ content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 6px;
      background: linear-gradient(180deg, {TERAKOTA}, {EMAS}); }}
  .kpi .ikon {{ float: right; width: 38px; height: 38px; display: grid; place-items: center; font-size: 1.15rem;
      border-radius: 11px; background: #F7EBDD; }}
  .kpi .label {{ color: {KAYU}; font-weight: 600; font-size: .83rem; }}
  .kpi .nilai {{ color: #2B1F1A; font-size: clamp(1.2rem, 1.7vw, 1.5rem); font-weight: 700; line-height: 1.2; margin: 6px 0 5px 0;
      overflow-wrap: anywhere; }}
  .kpi .nilai.kecil {{ font-size: 1.2rem; }}  .kpi .ket {{ color: #7A6A62; font-size: .8rem; min-height: 1.3em; }}
  .delta {{ display: inline-block; margin-right: 6px; padding: 1px 8px; border-radius: 99px; font-size: .76rem; font-weight: 700; }}
  .delta.naik {{ background: #E3F2EA; color: #2E7D5B; }}  .delta.turun {{ background: #FBE9E7; color: #B3261E; }}
  .delta.netral {{ background: #F1ECE6; color: #6B5A52; }}

  /* Kartu informasi umum, sorotan, dan narasi */
  .kartu, .rekom, .narasi {{ transition: box-shadow .18s ease; }}  .kartu:hover, .rekom:hover, .narasi:hover {{ box-shadow: 0 12px 22px -16px rgba(110,71,59,.6); }}
  .kartu {{ background: #FFFFFF; border: 1px solid var(--garis); border-radius: var(--radius); padding: 18px 20px; height: 100%; }}
  .kartu h4 {{ color: {TERAKOTA}; margin: 0 0 6px 0; }}  .kartu p, .kartu li {{ color: #4A3A33; font-size: .95rem; }}
  .langkah {{ display: flex; gap: 12px; align-items: flex-start; }}
  .langkah b.no {{ background: {EMAS}; color: #3A2A10; border-radius: 50%; min-width: 30px; height: 30px;
      display: grid; place-items: center; }}
  .sorotan {{ background: linear-gradient(135deg, #FFF9EC, #FFFFFF); border: 1px solid #EBDDB8; border-radius: var(--radius);
      padding: 14px 20px; margin: 4px 0 12px 0; }}
  .sorotan h4 {{ margin: 0 0 6px 0; color: {TERAKOTA}; font-size: .95rem; }}
  .sorotan ul {{ margin: 0; padding-left: 1.1rem; }}  .sorotan li {{ margin: 3px 0; color: #3A2D27; font-size: .92rem; }}

  /* Sidebar: merek, kartu akun, dan menu bergaya pil (bulatan radio disembunyikan) */
  [data-testid="stSidebar"] > div:first-child {{ background: linear-gradient(180deg, #F7EEE5 0%, #EFE2D6 100%); }}
  [data-testid="stSidebar"] {{ border-right: 1px solid var(--garis); }}  .merek {{ display: flex; gap: 10px; align-items: center; margin: 2px 0 14px 0; }}
  .merek b {{ display: block; color: {TERAKOTA}; font-family: var(--font-judul); font-size: 1.1rem; line-height: 1.15; }}
  .merek span {{ color: #7A6A62; font-size: .75rem; }}
  .judul-menu {{ margin: 6px 0 6px 4px; color: #8B7A70; font-size: .7rem; font-weight: 700; letter-spacing: .14em; }}
  .profil {{ display: flex; gap: 14px; align-items: center; background: #FFFFFF; border: 1px solid var(--garis);
      border-top: 5px solid {EMAS}; border-radius: var(--radius); padding: 18px 20px; margin-bottom: 12px; }}
  .profil .avatar {{ min-width: 58px; height: 58px; font-size: 1.3rem; }}
  .profil b {{ display: block; color: #2B1F1A; font-size: 1.1rem; }}  .profil span {{ color: #6B5A52; font-size: .85rem; }}
  .tag {{ display: inline-block; margin: 0 6px 6px 0; padding: 3px 12px; border-radius: 99px; font-size: .78rem;
      background: #F7EBDD; color: {KAYU}; font-weight: 600; }}
  .akun {{ display: flex; gap: 11px; align-items: center; background: #FFFFFF; border: 1px solid var(--garis);
      border-top: 4px solid {EMAS}; border-radius: var(--radius); padding: 11px 13px; margin-bottom: 12px; }}
  .avatar {{ min-width: 40px; height: 40px; display: grid; place-items: center; border-radius: 50%; color: #FFFFFF;
      font-weight: 700; background: linear-gradient(135deg, {TERAKOTA}, {KAYU}); }}
  .akun b {{ display: block; color: #2B1F1A; line-height: 1.25; }}  .akun span {{ color: #6B5A52; font-size: .78rem; line-height: 1.35; }}
  [data-testid="stSidebar"] [role="radiogroup"] {{ gap: 4px; }}
  [data-testid="stSidebar"] [role="radiogroup"] label {{ width: 100%; padding: 9px 12px; border-radius: 10px; transition: background .15s; }}
  [data-testid="stSidebar"] [role="radiogroup"] label:hover {{ background: #EBDDD0; }}
  [data-testid="stSidebar"] [role="radiogroup"] label div:not([data-testid="stMarkdownContainer"]):not(:has([data-testid="stMarkdownContainer"])) {{ display: none; }}
  [data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) {{ background: {TERAKOTA}; box-shadow: 0 8px 16px -10px {TERAKOTA}; }}
  [data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) * {{ color: #FFFFFF !important; font-weight: 600; }}

  /* Tombol, tab, dan kolom isian */
  .stButton > button, [data-testid="stFormSubmitButton"] > button, .stDownloadButton > button {{
      border-radius: 10px; font-weight: 600; transition: transform .12s ease, box-shadow .12s ease; }}
  .stButton > button:hover, .stDownloadButton > button:hover {{ transform: translateY(-1px); box-shadow: 0 8px 14px -10px rgba(110,71,59,.8); }}
  button[kind="primary"]:hover, button[kind="primaryFormSubmit"]:hover {{ background-color: {KAYU}; border-color: {KAYU}; }}
  /* Grafik Plotly tampil di dalam kartu putih bersih, sama gayanya dengan kartu KPI dan narasi */
  [data-testid="stPlotlyChart"] {{ background: #FFFFFF; border: 1px solid var(--garis); border-radius: var(--radius);
      padding: 8px 10px 2px 10px; box-shadow: 0 6px 16px -14px rgba(110,71,59,.55); }}
  .ulasan {{ background: #FFFFFF; border: 1px solid var(--garis); border-left: 5px solid {EMAS}; border-radius: var(--radius);
      padding: 10px 16px; margin: 0 0 8px 0; }}
  .ulasan .bintang {{ color: {EMAS}; letter-spacing: 2px; font-size: 1.05rem; }}  .ulasan .meta {{ color: #8B7A70; font-size: .8rem; margin-left: 8px; }}
  .ulasan p {{ margin: 4px 0 0 0; color: #2B1F1A; overflow-wrap: anywhere; }}
  /* Struk / bukti kunjungan digital */
  .struk {{ background: #FFFFFF; border: 1px solid var(--garis); border-top: 6px solid {TERAKOTA}; border-radius: var(--radius);
      padding: 14px 20px 16px 20px; box-shadow: 0 8px 18px -14px rgba(110,71,59,.6); }}
  .struk .kepala {{ display: flex; justify-content: space-between; align-items: baseline; gap: 10px; flex-wrap: wrap;
      border-bottom: 2px dashed var(--garis); padding-bottom: 8px; margin-bottom: 6px; }}
  .struk .kepala small {{ color: {KAYU}; font-weight: 700; letter-spacing: .08em; }}
  .struk .kepala b {{ font-family: var(--font-judul); font-size: 1.7rem; color: {TERAKOTA}; }}
  .struk .baris {{ display: flex; justify-content: space-between; gap: 16px; padding: 4px 0; border-bottom: 1px solid #F3EBE2; font-size: .92rem; }}
  .struk .baris span {{ color: #6B5A50; }}  .struk .baris b {{ color: #2B1F1A; text-align: right; }}
  .struk .total {{ display: flex; justify-content: space-between; align-items: baseline; gap: 10px; background: #F7EBDD;
      border: 1px solid {EMAS}; border-radius: 10px; padding: 8px 14px; margin-top: 10px; }}
  .struk .total span {{ color: {KAYU}; font-weight: 700; font-size: .82rem; }}  .struk .total b {{ font-size: 1.35rem; color: {TERAKOTA}; }}
  .target {{ background: #FFFFFF; border: 1px solid var(--garis); border-left: 5px solid {EMAS}; border-radius: var(--radius);
      padding: 14px 18px 16px 18px; margin: 6px 0 14px 0; box-shadow: 0 6px 16px -14px rgba(110,71,59,.55); }}
  .target .atas {{ display: flex; justify-content: space-between; align-items: baseline; gap: 12px; flex-wrap: wrap; }}
  .target .atas b {{ color: {KAYU}; }}  .target .persen {{ font-family: var(--font-judul); font-size: 1.5rem; color: {TERAKOTA}; font-weight: 700; }}
  .target .jalur {{ position: relative; height: 14px; border-radius: 999px; background: #F3E9DF; margin: 10px 0 8px 0; overflow: hidden; }}
  .target .isi {{ position: absolute; left: 0; top: 0; bottom: 0; border-radius: 999px; background: linear-gradient(90deg, {TERAKOTA}, {EMAS}); }}
  .target .proyeksi {{ position: absolute; top: 0; bottom: 0; background: repeating-linear-gradient(45deg, rgba(212,175,55,.35), rgba(212,175,55,.35) 6px, rgba(212,175,55,.18) 6px, rgba(212,175,55,.18) 12px); }}
  .target .ket {{ color: #6B5A50; font-size: .88rem; line-height: 1.5; }}
  .mode-simulasi {{ background: #FFF6DB; border: 1px dashed {EMAS}; color: {KAYU}; border-radius: var(--radius); padding: 10px 16px;
      margin-bottom: 14px; font-size: .9rem; }}
  /* Navigasi bawah: halaman aktif = merah terakota solid; semua menu lain = putih bersih, hover krem lembut */
  [class*="st-key-nav_ini"] button:disabled {{ opacity: 1 !important; background: #8B3A2B !important; color: #FFFFFF !important;
      border: 1.5px solid #8B3A2B !important; cursor: default; pointer-events: none; box-shadow: 0 10px 18px -12px #8B3A2B; }}
  [class*="st-key-nav_ini"] button:disabled * {{ color: #FFFFFF !important; }}
  [class*="st-key-nav_"] button:not(:disabled) {{ background: #FFFFFF !important; color: #2B1F1A !important;
      border: 1.5px solid #E6DDD3 !important; box-shadow: none; }}
  [class*="st-key-nav_"] button:not(:disabled) * {{ color: #2B1F1A !important; }}
  [class*="st-key-nav_"] button:not(:disabled):hover {{ background: #FBF3E8 !important; border-color: #DCC9B6 !important; transform: none; }}
  [class*="st-key-nav_"] button {{ height: auto; min-height: 3.2rem; padding-top: 6px; padding-bottom: 6px; }}
  [class*="st-key-nav_"] button p {{ white-space: normal; overflow: visible; text-overflow: clip; line-height: 1.3; }}
  [data-baseweb="tab-list"] {{ gap: 6px; border-bottom: 1px solid var(--garis); }}
  button[data-baseweb="tab"] {{ padding: 8px 16px; font-weight: 600; border-radius: 10px 10px 0 0; }}
  button[data-baseweb="tab"][aria-selected="true"] {{ background: #FFFFFF; color: {TERAKOTA}; }}
  [data-baseweb="tab-highlight"] {{ background-color: {EMAS}; height: 3px; }}
  input:focus, textarea:focus {{ border-color: {EMAS} !important; box-shadow: 0 0 0 2px rgba(212,175,55,.35) !important; }}
  [data-baseweb="select"]:focus-within {{ box-shadow: 0 0 0 2px rgba(212,175,55,.35); border-radius: 8px; }}

  /* Kartu rekomendasi */
  .rekom {{ background: #FFFFFF; border: 1px solid var(--garis); border-left: 6px solid {KAYU}; border-radius: var(--radius);
      padding: 16px 18px; margin-bottom: 14px; }}
  .rekom.tinggi {{ border-left-color: {TERAKOTA}; }}  .rekom.sedang {{ border-left-color: {EMAS}; }}  .rekom.info {{ border-left-color: #3E7C74; }}
  .rekom h4 {{ margin: 0 0 8px 0; color: #2B1F1A; font-size: 1.02rem; }}  .rekom p {{ margin: 8px 0 0 0; color: #4A3A33; font-size: .93rem; line-height: 1.55; }}
  .rekom p.aksi {{ background: #FAF3EA; border-radius: 8px; padding: 8px 10px; }}
  .chip {{ display: inline-block; font-size: .72rem; font-weight: 700; padding: 2px 10px; border-radius: 99px; letter-spacing: .03em; }}
  .chip.tinggi {{ background: {TERAKOTA}; color: #FFFFFF; }}  .chip.sedang {{ background: {EMAS}; color: #3A2A10; }}
  .chip.info {{ background: #3E7C74; color: #FFFFFF; }}

  /* Alur CRISP-DM */
  .crisp {{ display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 14px 0; }}
  .crisp span {{ border: 1px solid var(--garis); background: #FFFFFF; color: #6B5A52; border-radius: 99px; padding: 4px 12px; font-size: .8rem; }}
  .crisp span.aktif {{ background: {TERAKOTA}; border-color: {TERAKOTA}; color: #FFFFFF; font-weight: 600; }}

  /* Narasi laporan */
  .narasi {{ background: #FFFFFF; border: 1px solid var(--garis); border-left: 6px solid {EMAS}; border-radius: var(--radius);
      padding: 14px 20px; margin-bottom: 12px; }}
  .narasi h4 {{ color: {TERAKOTA}; margin: 0 0 6px 0; }}  .narasi p {{ margin: 0; color: #3A2D27; line-height: 1.65; }}

  /* Pemisah tombol pindah menu dan footer aplikasi */
  .navbawah {{ margin-top: 30px; border-top: 2px solid var(--garis); }}
  .kaki-app {{ display: flex; justify-content: space-between; flex-wrap: wrap; gap: 6px 18px; margin-top: 26px;
      padding-top: 12px; border-top: 1px solid var(--garis); color: #8B7A70; font-size: .78rem; }}
  /* ===== Tampilan modern: tipografi, kartu 16px, bayangan lembut, jarak lega ===== */
  :root {{ --radius: 16px; --bayang: 0 10px 30px -20px rgba(110,71,59,.55); --bayang-hover: 0 18px 36px -20px rgba(110,71,59,.62);
      --font-ui: 'Plus Jakarta Sans', 'Segoe UI', system-ui, -apple-system, Arial, sans-serif; }}
  html, body, .stApp, .stApp p, .stApp li, .stApp label, .stApp input, .stApp textarea, .stApp button, .stApp select, .stApp table,
  [data-baseweb="select"], [data-baseweb="tab"], [data-testid="stMarkdownContainer"], [data-testid="stCaptionContainer"],
  [data-testid="stWidgetLabel"] {{ font-family: var(--font-ui); }}
  h4, h5, h6, [data-testid="stHeading"] :is(h4, h5, h6), [data-testid="stMarkdownContainer"] :is(h4, h5, h6) {{ font-family: var(--font-ui); }}
  h1, h2, h3, [data-testid="stHeading"] :is(h1, h2, h3), [data-testid="stMarkdownContainer"] :is(h1, h2, h3),
  .banner h1, .kartu h4, .sorotan h4, .narasi h4 {{ font-family: var(--font-judul); }}
  .block-container {{ padding-top: 2rem; padding-bottom: 4rem; }}
  .block-container [data-testid="stVerticalBlock"] {{ gap: 1.15rem; }}
  .kpi, .kartu, .rekom, .narasi, .target, .struk, .ulasan, .profil, [data-testid="stPlotlyChart"] {{ box-shadow: var(--bayang); }}
  .kpi:hover, .kartu:hover, .rekom:hover, .narasi:hover {{ box-shadow: var(--bayang-hover); }}
  .kartu {{ padding: 20px 22px; }}  .sorotan {{ padding: 16px 22px; }}
  .stButton > button, [data-testid="stFormSubmitButton"] > button, .stDownloadButton > button {{ border-radius: 12px; }}
  [data-testid="stExpander"] details {{ border: 1px solid var(--garis); border-radius: var(--radius); background: #FFFFFF; box-shadow: var(--bayang); overflow: hidden; }}
  [data-testid="stExpander"] summary {{ padding: 12px 18px; font-weight: 600; }}
  [data-testid="stVerticalBlockBorderWrapper"] {{ border-radius: var(--radius); }}
  [data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] .penanda-kartu) {{
      background: #FFFFFF; border: 1px solid var(--garis); border-radius: var(--radius); box-shadow: var(--bayang); padding: 22px 24px 20px 24px; }}
  [data-testid="stDataFrame"] {{ border-radius: 12px; overflow: hidden; }}

  /* Sidebar yang lebih lega: hanya merek, akun, menu, dan sakelar simulasi */
  [data-testid="stSidebar"] .merek {{ margin: 8px 0 26px 0; }}
  [data-testid="stSidebar"] .akun {{ padding: 15px 17px; margin-bottom: 28px; }}
  [data-testid="stSidebar"] .judul-menu {{ margin: 2px 0 12px 6px; }}
  [data-testid="stSidebar"] [role="radiogroup"] {{ gap: 7px; }}
  [data-testid="stSidebar"] [role="radiogroup"] label {{ padding: 12px 15px; }}
  [data-testid="stSidebar"] hr {{ margin: 1.7rem 0 1.3rem 0; }}
  [data-testid="stSidebar"] [data-testid="stVerticalBlock"] {{ gap: 1rem; }}

  /* Panel filter dashboard dan form Input Data (tata letak loket) */
  .judul-filter {{ margin: 6px 0 -4px 0; color: #8B7A70; font-size: .7rem; font-weight: 700; letter-spacing: .14em; }}
  .judul-form {{ font-weight: 700; font-size: 1.08rem; color: #2B1F1A; margin: 0 0 2px 0; }}
  .sub-form {{ display: flex; align-items: center; gap: 10px; margin: 6px 0 0 0; padding-top: 14px; border-top: 1px dashed var(--garis);
      color: {KAYU}; font-size: .72rem; font-weight: 700; letter-spacing: .12em; text-transform: uppercase; }}
  .sub-form.pertama {{ margin-top: 4px; padding-top: 0; border-top: 0; }}
  .sub-form b {{ display: grid; place-items: center; min-width: 22px; height: 22px; border-radius: 50%; background: {EMAS}; color: #3A2A10;
      font-size: .74rem; letter-spacing: 0; }}
  .struk.pratinjau {{ border-top-color: {EMAS}; background: linear-gradient(180deg, #FFFCF2 0%, #FFFFFF 45%); }}
  .struk .kepala b.draf {{ font-family: var(--font-ui); font-size: .74rem; letter-spacing: .02em; color: #7A5A12; background: #FFF1C9;
      border: 1px solid #EBD79A; border-radius: 99px; padding: 2px 11px; }}
  .struk {{ margin-bottom: 14px; }}
  .kpi .ikon {{ position: absolute; top: 14px; right: 16px; float: none; }}  .kpi .label {{ padding-right: 48px; }}
  .kpi .nilai {{ overflow-wrap: break-word; }}
  .struk .petunjuk {{ margin: 14px 0 0 0; color: #7A6A62; font-size: .82rem; line-height: 1.55; }}
  [data-testid="stElementContainer"][height="0px"] {{ position: absolute; width: 0; height: 0; margin: 0; padding: 0; overflow: hidden; }}
</style>
"""

# CSS tambahan khusus halaman login: sembunyikan sidebar, pola bata di latar, dan form sebagai kartu login
CSS_LOGIN = f"""
<style>
  [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"],
  [data-testid="stHeader"] {{ display: none; }}
  .stApp {{ background-color: {KREM};
      background-image: radial-gradient(1200px 500px at 50% -10%, #F1DFD2 0%, transparent 60%),
                        linear-gradient(90deg, rgba(139,58,43,.045) 1px, transparent 1px),
                        linear-gradient(0deg, rgba(139,58,43,.045) 1px, transparent 1px);
      background-size: auto, 34px 17px, 34px 17px; }}
  .block-container {{ padding-top: 7vh; }}
  [data-testid="stForm"] {{
      background: #FFFFFF; border: 1px solid #E8DFD6; border-top: 6px solid {TERAKOTA};
      border-radius: 16px; padding: 28px 30px 24px 30px; box-shadow: 0 24px 48px -28px rgba(110,71,59,.55);
  }}
  .login-kepala {{ text-align: center; margin-bottom: 6px; }}
  .login-kepala .judul {{ margin: 8px 0 2px 0; font-size: 1.55rem; font-weight: 700; color: {TERAKOTA};
      font-family: 'Playfair Display', Georgia, 'Times New Roman', serif; }}
  .login-kepala p {{ color: #6B5A52; margin: 0; font-size: .92rem; }}
  .fitur-login {{ display: flex; flex-wrap: wrap; gap: 8px; justify-content: center; margin-top: 18px; }}
  .fitur-login span {{ background: rgba(255,255,255,.8); border: 1px solid #E8DFD6; border-radius: 99px;
      padding: 4px 12px; font-size: .78rem; color: #6B5A52; }}
  .login-kaki {{ text-align: center; color: #8B7A70; font-size: .8rem; margin-top: 14px; }}
</style>
"""


def html_rapat(teks: str) -> str:
    """Meratakan HTML jadi satu baris. Tanpa ini, Markdown menganggap teks berindentasi setelah baris kosong sebagai blok kode."""
    return " ".join(baris.strip() for baris in teks.strip().splitlines())


def logo_svg(lebar: int = 84) -> str:
    """Logo candi bentar (gerbang terbelah khas Majapahit) dengan matahari emas di tengahnya."""
    return html_rapat(f"""
    <svg viewBox="0 0 28 24" width="{lebar}" height="{lebar * 6 // 7}" xmlns="http://www.w3.org/2000/svg" aria-label="Candi Bentar">
      <circle cx="14" cy="11" r="3.4" fill="{EMAS}"/>
      <path d="M1 23V18H4V14H7V10H9.5V3H12V23Z M27 23V18H24V14H21V10H18.5V3H16V23Z" fill="{TERAKOTA}"/>
    </svg>""")


LOGO_SVG = logo_svg()

# Agar aplikasi web bisa dipasang di layar utama ponsel (PWA) tanpa mengubah tampilannya: manifest dan ikon ada di folder static/
# (server.enableStaticServing di .streamlit/config.toml), lalu skrip kecil ini memasang <link rel="manifest"> dan meta tema di <head>.
# Di Streamlit Community Cloud aplikasi berjalan di dalam iframe, jadi tag dipasang di dokumen induk dan dokumen paling atas bila boleh diakses.
SKRIP_PWA = """<script>(function () {
  var dok = [];
  try { dok.push(window.parent.document); } catch (e) {}
  try { if (window.top !== window.parent) dok.push(window.top.document); } catch (e) {}
  if (!dok.length) return;
  var dasar = dok[0].baseURI, statis = function (f) { return new URL("app/static/" + f, dasar).href; };
  dok.forEach(function (d) {
    try {
      if (d.head.querySelector("link[data-bejijong]")) return;
      d.querySelectorAll('link[rel="manifest"]').forEach(function (e) { e.remove(); });
      var tambah = function (tag, atribut) {
        var e = d.createElement(tag); atribut["data-bejijong"] = "1";
        Object.keys(atribut).forEach(function (k) { e.setAttribute(k, atribut[k]); }); d.head.appendChild(e);
      };
      tambah("link", {rel: "manifest", href: statis("manifest.json")});
      tambah("link", {rel: "apple-touch-icon", href: statis("apple-touch-icon.png")});
      tambah("meta", {name: "theme-color", content: "#8B3A2B"});
      tambah("meta", {name: "mobile-web-app-capable", content: "yes"});
      tambah("meta", {name: "apple-mobile-web-app-capable", content: "yes"});
      tambah("meta", {name: "apple-mobile-web-app-title", content: "Majapahit"});
    } catch (e) {}
  });
})();</script>"""


def pasang_pwa() -> None:
    """Memasang manifest PWA. Gagal diam-diam (aplikasi tetap normal) bila komponen tidak tersedia atau folder static/ tidak ikut ter-deploy."""
    try:
        import streamlit.components.v1 as komponen
        komponen.html(SKRIP_PWA, height=0)
    except Exception:   # noqa: BLE001 - PWA hanya tambahan
        pass


def di_dalam_apk() -> bool:
    """True bila halaman dibuka dari aplikasi Android pembungkus (android/), yang menambahkan 'BejijongApp/versi' ke User-Agent."""
    try:
        return "BejijongApp/" in str(st.context.headers.get("User-Agent", ""))
    except Exception:   # noqa: BLE001 - st.context tidak tersedia di versi lama
        return False

# Template Plotly "Majapahit": satu tempat untuk font, warna, garis bantu, dan tooltip semua grafik.
# Dipakai lewat tampil_grafik(), jadi grafik baru otomatis ikut tema tanpa pengaturan tambahan.
pio.templates["majapahit"] = go.layout.Template(layout=dict(
    font=dict(family="Source Sans, 'Source Sans Pro', 'Segoe UI', Arial, sans-serif", color="#3A2D27", size=13),
    colorway=WARNA_GRAFIK,
    colorscale=dict(sequential=SKALA_PANAS, sequentialminus=SKALA_PANAS, diverging=[[0, KAYU], [0.5, "#FBF3E8"], [1, TERAKOTA]]),
    title=dict(font=dict(size=16, color=KAYU), x=0.01, xanchor="left"),
    xaxis=dict(gridcolor="#F0E8DF", linecolor="#D9CFC5", zerolinecolor="#E8DFD6", ticks="outside", tickcolor="#D9CFC5"),
    yaxis=dict(gridcolor="#F0E8DF", linecolor="rgba(0,0,0,0)", zerolinecolor="#E8DFD6"),
    hoverlabel=dict(bgcolor="#FFFFFF", bordercolor=TERAKOTA, font=dict(color="#2B1F1A", size=13)),
    legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(size=12)),
))


# ---------- Komponen tampilan bersama ----------
def delta_html(ubah: float | None) -> str:
    """Pil perubahan untuk kartu KPI. `ubah` berupa pecahan (0.12 berarti naik 12%). None berarti tidak ada pembanding."""
    if ubah is None or not np.isfinite(ubah):
        return ""
    if abs(ubah) < 0.0005:
        return '<span class="delta netral">▬ 0%</span>'
    naik = ubah > 0
    panah = "▲" if naik else "▼"
    return f'<span class="delta {"naik" if naik else "turun"}">{panah} {abs(ubah):.1%}</span>'


def kpi_kartu(ikon: str, label: str, nilai: str, ket: str = "", delta: float | None = None, kecil: bool = False) -> str:
    """HTML satu kartu KPI. Semua teks di-escape karena sebagian berasal dari data unggahan."""
    kelas = "nilai kecil" if kecil else "nilai"
    return html_rapat(f"""<div class="kpi"><div class="ikon">{ikon}</div><div class="label">{escape(label)}</div>
        <div class="{kelas}">{escape(nilai).replace("Rp ", "Rp&nbsp;")}</div><div class="ket">{delta_html(delta)}{escape(ket)}</div></div>""")


def baris_kpi(daftar: list[dict]) -> None:
    """Menampilkan deretan kartu KPI. Tiap elemen berisi argumen kpi_kartu: ikon, label, nilai, ket, delta, kecil."""
    for kolom, kpi in zip(st.columns(len(daftar)), daftar):
        kolom.markdown(kpi_kartu(**kpi), unsafe_allow_html=True)


def tampil_sorotan(poin: list[str], judul: str = "💡 Sorotan otomatis dari data") -> None:
    """Kotak ringkas berisi temuan utama. Isi `poin` boleh memuat tag <b>, teks dari data harus sudah di-escape."""
    if poin:
        daftar = "".join(f"<li>{p}</li>" for p in poin)
        st.markdown(f'<div class="sorotan"><h4>{judul}</h4><ul>{daftar}</ul></div>', unsafe_allow_html=True)


def inisial(nama: str) -> str:
    """Huruf awal nama untuk avatar: 'Admin Desa' menjadi 'AD'."""
    return "".join(kata[0] for kata in str(nama).split()[:2]).upper() or "?"


def footer_app() -> None:
    st.markdown(html_rapat(f"""<div class="kaki-app"><span>© {hari_ini_wib().year} LP3SDM Sanggar Bhagaskara · Kampung Majapahit Bejijong</span>
        <span>Proyek MSIB UNESA · Versi {VERSI_APLIKASI}</span></div>"""), unsafe_allow_html=True)


# ============================================================================
# 3. FUNGSI DATA
# ============================================================================
_VERSI_BARU = tuple(int(x) for x in st.__version__.split(".")[:2]) >= (1, 50)


def tampil_grafik(fig) -> None:
    """Menampilkan grafik Plotly selebar kolom (kompatibel versi Streamlit lama dan baru)."""
    fig.update_layout(
        template="plotly_white+majapahit", margin=dict(l=10, r=10, t=50, b=10),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
    )
    konfigurasi = {"displayModeBar": False}   # bilah alat Plotly disembunyikan agar tampilan bersih (juga di HP)
    if _VERSI_BARU:
        st.plotly_chart(fig, width="stretch", config=konfigurasi)
    else:
        st.plotly_chart(fig, use_container_width=True, config=konfigurasi)


def tampil_tabel(df: pd.DataFrame, **kwargs) -> None:
    """Menampilkan tabel selebar kolom (kompatibel versi Streamlit lama dan baru)."""
    if _VERSI_BARU:
        st.dataframe(df, width="stretch", **kwargs)
    else:
        st.dataframe(df, use_container_width=True, **kwargs)


def lebar_penuh() -> dict:
    """Argumen 'tombol selebar kolom' yang sesuai versi Streamlit terpasang (dipakai sebagai **kwargs)."""
    return {"width": "stretch"} if _VERSI_BARU else {"use_container_width": True}


def rupiah(angka: float) -> str:
    """Format 'Rp 25.000.000' dengan pemisah ribuan titik."""
    return "Rp " + f"{angka:,.0f}".replace(",", ".")


def angka_id(angka: float) -> str:
    """Format 1250 menjadi '1.250'."""
    return f"{angka:,.0f}".replace(",", ".")


def rapikan_nama_kolom(df: pd.DataFrame) -> pd.DataFrame:
    """
    Salinan tabel dengan nama kolom yang enak dibaca (tanpa garis bawah), khusus untuk TAMPILAN. Kolom di luar LABEL_KOLOM
    cukup diganti garis bawahnya dengan spasi. Data asli tidak berubah, jadi simpan/ekspor tetap memakai nama kolom internal.
    """
    return df.rename(columns=lambda nama: LABEL_KOLOM.get(nama, str(nama).replace("_", " ")))


def konfigurasi_tabel_kunjungan(dengan_tanggal: bool = False) -> dict:
    """column_config untuk tabel data kunjungan yang sudah lewat rapikan_nama_kolom() (kuncinya label baca, bukan nama internal)."""
    L = LABEL_KOLOM
    konfigurasi = {
        L["Jumlah_Pengunjung"]: st.column_config.NumberColumn(format="%d"),
        L["Harga_Tiket_Per_Orang"]: st.column_config.NumberColumn(format="Rp %d"),
        L["Total_Pendapatan"]: st.column_config.NumberColumn(format="Rp %d"),
        L["Tingkat_Kepuasan"]: st.column_config.NumberColumn(format="%.1f"),
    }
    if dengan_tanggal:
        konfigurasi[L["Tanggal"]] = st.column_config.DateColumn(format="YYYY-MM-DD")
    return konfigurasi


def rapikan_angka(tabel: pd.DataFrame) -> pd.DataFrame:
    """
    Salinan tabel khusus untuk TAMPILAN: bilangan bulat diberi pemisah ribuan titik (3.410),
    desimal dibulatkan (kepuasan 2 angka, lainnya 1 angka). Data asli tetap numerik untuk unduhan.
    """
    tampil = tabel.copy()
    for kolom in tampil.columns:
        if pd.api.types.is_integer_dtype(tampil[kolom]):
            tampil[kolom] = tampil[kolom].map(angka_id)
        elif pd.api.types.is_float_dtype(tampil[kolom]):
            desimal = 2 if "Kepuasan" in str(kolom) else 1
            tampil[kolom] = tampil[kolom].map(lambda x, d=desimal: "-" if pd.isna(x) else f"{x:.{d}f}")
    return tampil


def persen(nilai: float) -> str:
    """Format 0.4312 menjadi '43%'."""
    return f"{nilai:.0%}"


def tgl_id(ts) -> str:
    """Format tanggal gaya Indonesia: '12 Nov 2026'."""
    return f"{ts.day} {NAMA_BULAN[ts.month - 1]} {ts.year}"


def label_bulan(ts, penuh: bool = False) -> str:
    """Format bulan: 'Nov 2026' atau, bila penuh=True, 'November 2026'."""
    nama = (NAMA_BULAN_PENUH if penuh else NAMA_BULAN)[ts.month - 1]
    return f"{nama} {ts.year}"


def data_cadangan(n: int = 300, seed: int = 7) -> pd.DataFrame:
    """DataFrame sintetis otomatis bila tidak ada unggahan dan file sampel tidak ditemukan."""
    rng = np.random.default_rng(seed)
    tanggal = hari_ini_ts() - pd.to_timedelta(rng.integers(0, 365, n), unit="D")
    kat = rng.choice(PILIHAN_KATEGORI, n, p=[0.5, 0.12, 0.28, 0.10])
    df = pd.DataFrame({
        "Tanggal": tanggal,
        "Kategori_Pengunjung": kat,
        "Saluran_Pemasaran": rng.choice(PILIHAN_SALURAN, n),
        "Asal_Kota": np.where(kat == "Wisatawan Mancanegara", "Mancanegara", rng.choice(KOTA_DATA_CONTOH, n)),
        "Jumlah_Pengunjung": rng.integers(2, 51, n),
        "Harga_Tiket_Per_Orang": rng.integers(10, 26, n) * 1000,
        "Tingkat_Kepuasan": np.round(np.clip(rng.normal(4.3, 0.6, n), 1.0, 5.0), 1),
    })
    df["Total_Pendapatan"] = df["Jumlah_Pengunjung"] * df["Harga_Tiket_Per_Orang"]
    return df[KOLOM_WAJIB].sort_values("Tanggal").reset_index(drop=True)


_RIBUAN_TITIK = re.compile(r"^-?[1-9]\d{0,2}(\.\d{3})+$")   # 1.250 atau 1.250.000 (penulisan Indonesia)
_RIBUAN_KOMA = re.compile(r"^-?[1-9]\d{0,2}(,\d{3})+$")     # 1,250 (penulisan Inggris)


def _teks_ke_angka(nilai) -> float:
    """Satu sel menjadi angka. Memahami 'Rp 15.000', '1.250.000', '4,5', dan '4.5'. Yang tidak terbaca menjadi NaN."""
    if nilai is None or isinstance(nilai, bool):
        return np.nan
    if isinstance(nilai, (int, float, np.number)):
        return float(nilai)
    teks = re.sub(r"(?i)^\s*(?:rp\.?|idr)\s*", "", str(nilai)).replace(" ", "").replace(" ", "")
    if not teks:
        return np.nan
    if "." in teks and "," in teks:   # pemisah yang muncul paling akhir adalah desimal, yang lain ribuan
        desimal = "." if teks.rfind(".") > teks.rfind(",") else ","
        teks = teks.replace("," if desimal == "." else ".", "").replace(desimal, ".")
    elif _RIBUAN_TITIK.match(teks):
        teks = teks.replace(".", "")
    elif _RIBUAN_KOMA.match(teks):
        teks = teks.replace(",", "")
    else:
        teks = teks.replace(",", ".")
    try:
        return float(teks)
    except ValueError:
        return np.nan


def _ke_angka(seri: pd.Series) -> pd.Series:
    """pd.to_numeric yang juga membaca angka bergaya Indonesia (CSV dari Excel berbahasa Indonesia memakai titik ribuan dan koma desimal)."""
    if pd.api.types.is_numeric_dtype(seri):
        return pd.to_numeric(seri, errors="coerce")
    hasil = seri.map(_teks_ke_angka).astype("float64")
    if hasil.notna().all() and (hasil % 1 == 0).all():
        return hasil.astype("int64")
    return hasil


_BULAN_ID = {"januari": "January", "pebruari": "February", "februari": "February", "maret": "March", "mei": "May", "juni": "June",
             "juli": "July", "agu": "Aug", "agt": "Aug", "agustus": "August", "okt": "Oct", "oktober": "October", "nop": "Nov",
             "nopember": "November", "des": "Dec", "desember": "December"}   # nama bulan Indonesia yang berbeda dari bahasa Inggris


def _bulan_inggris(teks: str) -> str:
    """'7 Januari 2026' menjadi '7 January 2026' agar bisa dibaca pandas."""
    return re.sub(r"[A-Za-z]+", lambda m: _BULAN_ID.get(m.group(0).lower(), m.group(0)), teks)


def _ke_tanggal(seri: pd.Series) -> pd.Series:
    """
    Tanggal ISO (2026-01-15) dan sel tanggal Excel dibaca apa adanya. Teks bergaya Indonesia seperti 15/01/2026 atau 05-01-2026
    dibaca HARI lebih dulu. Angka murni dianggap nomor seri tanggal Excel.
    """
    if pd.api.types.is_datetime64_any_dtype(seri):
        return seri
    if pd.api.types.is_numeric_dtype(seri):
        return pd.to_datetime(seri, unit="D", origin="1899-12-30", errors="coerce")
    hasil = pd.to_datetime(seri, errors="coerce", format="ISO8601")
    sisa = hasil.isna() & seri.notna()
    if not sisa.any():
        return hasil
    teks = seri.astype(str).str.strip()
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for bentuk in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%Y %H:%M", "%d-%m-%Y %H:%M", "%d/%m/%y", "%d-%m-%y"):
            hasil = hasil.where(~sisa, pd.to_datetime(teks, format=bentuk, errors="coerce"))   # satu bentuk per putaran: kolom boleh bercampur
            sisa = hasil.isna() & seri.notna()
            if not sisa.any():
                return hasil
        sisanya = teks[sisa].map(lambda t: pd.to_datetime(_bulan_inggris(t), errors="coerce", dayfirst=True))   # bentuk lain (mis. "7 Januari 2026"), satu per satu
        return hasil.where(~sisa, sisanya.reindex(hasil.index))


def bersihkan(df: pd.DataFrame, lengkap: bool = False) -> pd.DataFrame:
    """
    Merapikan nama kolom dan tipe data. Melempar ValueError bila kolom wajib tidak lengkap.
    Header boleh memakai nama asli ber-underscore ("Asal_Kota") atau label baca ("Asal Kota", "Harga Tiket / Orang");
    hasilnya selalu memakai nama asli di KOLOM_WAJIB. Angka bergaya Indonesia ("Rp 15.000", "4,5") dan tanggal hari/bulan/tahun
    ikut dibaca. Sel teks yang kosong menjadi "Tidak diketahui". Dengan lengkap=True, kolom Dicatat_Oleh dan Waktu_Input ikut dibawa.
    """
    df = df.copy()
    df.columns = [PETA_KOLOM.get(_kunci_kolom(c), str(c).strip()) for c in df.columns]
    df = df.loc[:, ~df.columns.duplicated()]   # bila dua header menunjuk kolom yang sama, pakai yang pertama
    if "Total_Pendapatan" not in df.columns and {"Jumlah_Pengunjung", "Harga_Tiket_Per_Orang"} <= set(df.columns):
        df["Total_Pendapatan"] = _ke_angka(df["Jumlah_Pengunjung"]) * _ke_angka(df["Harga_Tiket_Per_Orang"])
    hilang = [c for c in KOLOM_WAJIB if c not in df.columns]
    if hilang:
        raise ValueError("Kolom wajib tidak ditemukan: " + ", ".join(LABEL_KOLOM[c] for c in hilang))
    df = df.reindex(columns=KOLOM_LENGKAP if lengkap else KOLOM_WAJIB).copy()
    df["Tanggal"] = _ke_tanggal(df["Tanggal"])
    for kolom in ["Jumlah_Pengunjung", "Harga_Tiket_Per_Orang", "Total_Pendapatan", "Tingkat_Kepuasan"]:
        df[kolom] = _ke_angka(df[kolom])
    for kolom in ["Kategori_Pengunjung", "Saluran_Pemasaran", "Asal_Kota"]:
        teks = df[kolom].fillna("").astype(str).str.strip()
        df[kolom] = teks.where(~teks.str.lower().isin(["", "nan", "none", "<na>"]), "Tidak diketahui")
    df = df.dropna(subset=["Tanggal", "Jumlah_Pengunjung"]).reset_index(drop=True)
    if df.empty:
        raise ValueError("File tidak memiliki baris data yang valid.")
    return df


BATAS_INT = 2_147_483_647   # batas kolom INTEGER di PostgreSQL


def _layakkan(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """
    Menyaring baris hasil bersihkan() agar lolos aturan tabel kunjungan_petugas (jumlah > 0 dan bulat, harga dan total >= 0,
    kepuasan 1 sampai 5 atau kosong). Harga atau total yang kosong dilengkapi dari kolom lainnya. Baris yang melanggar aturan TIDAK
    dimasukkan; nilai kepuasan di luar 1 sampai 5 dikosongkan. Mengembalikan (baris layak, catatan untuk pengguna).
    """
    df = df.copy()
    jumlah = df["Jumlah_Pengunjung"]
    df["Harga_Tiket_Per_Orang"] = df["Harga_Tiket_Per_Orang"].fillna((df["Total_Pendapatan"] / jumlah.where(jumlah > 0)).round())
    df["Total_Pendapatan"] = df["Total_Pendapatan"].fillna(jumlah * df["Harga_Tiket_Per_Orang"])
    baik = ((jumlah > 0) & (jumlah % 1 == 0) & (jumlah <= BATAS_INT)
            & df["Harga_Tiket_Per_Orang"].between(0, BATAS_INT) & df["Total_Pendapatan"].between(0, 9e15)
            & df["Tanggal"].dt.year.between(2000, 2100))
    catatan = []
    if (~baik).any():
        catatan.append(f"{angka_id(int((~baik).sum()))} baris dilewati karena tanggal, jumlah, harga, atau totalnya tidak valid")
    layak = df[baik].copy()
    for kolom in ["Jumlah_Pengunjung", "Harga_Tiket_Per_Orang", "Total_Pendapatan"]:
        layak[kolom] = layak[kolom].round().astype("int64")
    puas = layak["Tingkat_Kepuasan"]
    luar = puas.notna() & ~puas.between(1, 5)
    if luar.any():
        layak.loc[luar, "Tingkat_Kepuasan"] = np.nan
        catatan.append(f"{angka_id(int(luar.sum()))} nilai kepuasan di luar 1 sampai 5 dikosongkan")
    return layak.reset_index(drop=True), catatan


def _tabel_ke_bersih(mentah: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """
    bersihkan() untuk satu tabel hasil baca. Bila header tidak ada di baris pertama (misalnya ada judul laporan di atasnya),
    barisnya dicari di 15 baris pertama. Mengembalikan (tabel bersih, jumlah baris yang dibuang karena tanpa tanggal atau jumlah).
    """
    try:
        hasil = bersihkan(mentah)
        return hasil, len(mentah) - len(hasil)
    except ValueError as galat:
        pertama = galat
    lebar = mentah.shape[1]
    semua = pd.concat([pd.DataFrame([list(mentah.columns)], columns=range(lebar)), mentah.set_axis(range(lebar), axis=1)],
                      ignore_index=True)
    for i in range(min(15, len(semua))):
        sel = semua.iloc[i].tolist()
        if sum(_kunci_kolom(c) in PETA_KOLOM for c in sel) >= 4:
            data = semua.iloc[i + 1:].reset_index(drop=True)
            data.columns = [str(c) for c in sel]
            hasil = bersihkan(data)
            return hasil, len(data) - len(hasil)
    raise pertama


def _baca_teks_tabel(isi: bytes) -> pd.DataFrame:
    """CSV/TSV/TXT: sandi karakter dan pemisah (koma, titik koma, tab, atau garis tegak) ditebak otomatis."""
    for sandi in ("utf-8-sig", "cp1252"):
        try:
            teks = isi.decode(sandi)
            break
        except UnicodeDecodeError:
            continue
    else:
        teks = isi.decode("latin-1")
    contoh = "\n".join([b for b in teks.splitlines() if b.strip()][:5])
    pemisah = max(",;\t|", key=contoh.count)
    try:
        return pd.read_csv(io.StringIO(teks), sep=pemisah, skipinitialspace=True, dtype=str)   # semua teks: "15.000" tidak boleh dibaca sebagai 15,0
    except pd.errors.EmptyDataError as galat:
        raise ValueError("Berkas tidak berisi data.") from galat
    except pd.errors.ParserError as galat:
        raise ValueError(f"Jumlah kolom antar baris tidak konsisten ({galat}).") from galat


def _baca_json_tabel(isi: bytes) -> pd.DataFrame:
    """JSON berisi daftar objek [{...}, {...}], atau {"data": [{...}]}, atau kolom demi kolom {"Tanggal": [...], ...}."""
    try:
        data = json.loads(isi.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError) as galat:
        raise ValueError("Isi JSON tidak valid.") from galat
    if isinstance(data, dict) and len(data) == 1 and isinstance(next(iter(data.values())), list):
        data = next(iter(data.values()))
    try:
        return pd.DataFrame(data)
    except ValueError as galat:
        raise ValueError("Susunan JSON tidak dikenali sebagai tabel.") from galat


def baca_data_bersih(nama: str, isi: bytes) -> tuple[pd.DataFrame, list[str]]:
    """
    Membaca satu berkas data kunjungan menjadi tabel bersih (kolom KOLOM_WAJIB). Format: Excel (.xlsx, .xlsm, .xls; SEMUA lembar yang
    memuat kolom wajib dibaca), CSV, TSV, TXT, dan JSON. Mengembalikan (tabel, catatan untuk pengguna).
    Melempar ValueError dengan pesan yang bisa dibaca pengguna bila berkas tidak bisa dipakai.
    """
    ekstensi = Path(nama).suffix.lower()
    if ekstensi not in EKSTENSI_DATA:
        raise ValueError(f"Format {ekstensi or 'tanpa ekstensi'} belum didukung. Gunakan " + ", ".join(EKSTENSI_DATA) + ".")
    if not isi:
        raise ValueError("Berkas kosong.")
    catatan, bagian, dibuang = [], [], 0
    if ekstensi in (".xlsx", ".xlsm", ".xls"):
        try:
            buku = pd.ExcelFile(io.BytesIO(isi), engine="xlrd" if ekstensi == ".xls" else "openpyxl")   # mesin ditulis eksplisit agar bebas peringatan pandas
        except Exception as galat:   # noqa: BLE001 - zip rusak, bukan Excel, kata sandi, dan sebagainya
            raise ValueError("Berkas Excel tidak bisa dibuka (rusak, diberi kata sandi, atau bukan file Excel).") from galat
        gagal = []
        with buku:
            for lembar in buku.sheet_names:
                try:
                    tabel, buang = _tabel_ke_bersih(pd.read_excel(buku, sheet_name=lembar))
                except ValueError as galat:
                    gagal.append(f"lembar '{lembar}': {galat}")
                    continue
                bagian.append(tabel)
                dibuang += buang
        if not bagian:
            raise ValueError("; ".join(gagal) or "Tidak ada lembar di berkas ini.")
        if gagal:
            catatan.append(f"{len(gagal)} lembar dilewati karena tidak memuat kolom wajib")
        elif len(bagian) > 1:
            catatan.append(f"{len(bagian)} lembar digabung")
    else:
        mentah = _baca_json_tabel(isi) if ekstensi == ".json" else _baca_teks_tabel(isi)
        tabel, dibuang = _tabel_ke_bersih(mentah)
        bagian.append(tabel)
    hasil = pd.concat(bagian, ignore_index=True)
    if len(hasil) > MAKS_BARIS_IMPOR:
        raise ValueError(f"Berkas memuat {angka_id(len(hasil))} baris, melebihi batas {angka_id(MAKS_BARIS_IMPOR)} baris per berkas. Pecah menjadi beberapa berkas.")
    if dibuang:
        catatan.append(f"{angka_id(dibuang)} baris tanpa tanggal atau jumlah yang valid dilewati")
    return hasil, catatan


@st.cache_data(show_spinner=False)
def muat_sampel(mtime: float) -> pd.DataFrame:
    """Membaca file sampel. Argumen `mtime` membuat cache diperbarui saat file berubah."""
    return bersihkan(pd.read_excel(FILE_SAMPEL, engine="openpyxl"))


# ---------- Penyimpanan input petugas: PostgreSQL (Supabase) dengan cadangan CSV ----------
SQL_BUAT_TABEL = f"""
CREATE TABLE IF NOT EXISTS {TABEL_PETUGAS} (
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
)"""
# Di Supabase, tabel pada skema public ikut terbuka lewat REST API proyek bila RLS mati. Dengan RLS aktif dan tanpa policy,
# hanya koneksi database langsung (peran postgres, yang dipakai aplikasi ini) yang bisa membaca dan menulis.
SQL_AMANKAN = f"ALTER TABLE {TABEL_PETUGAS} ENABLE ROW LEVEL SECURITY"
SQL_SIMPAN = (f"INSERT INTO {TABEL_PETUGAS} (" + ", ".join(f'"{k}"' for k in KOLOM_LENGKAP) + ") VALUES ("
              + ", ".join(f":{k}" for k in KOLOM_LENGKAP) + ")")
KOLOM_DB = ["id"] + KOLOM_LENGKAP + ["Diubah_Oleh", "Waktu_Ubah"]
KOLOM_SURVEI = ["Waktu", "Rating", "Ulasan", "Kategori_Pengunjung"]

# Kolom audit, tabel survei, dan tabel pengaturan dibuat terpisah dari tabel utama. Bila salah satunya gagal
# (misalnya hak akses akun database terbatas), penyimpanan kunjungan tetap berjalan dan fitur terkait dinonaktifkan.
SQL_TAMBAHAN = {
    "audit": [
        f'ALTER TABLE {TABEL_PETUGAS} ADD COLUMN IF NOT EXISTS "Diubah_Oleh" TEXT',
        f'ALTER TABLE {TABEL_PETUGAS} ADD COLUMN IF NOT EXISTS "Waktu_Ubah" TIMESTAMP',
    ],
    "survei": [
        f"""CREATE TABLE IF NOT EXISTS {TABEL_SURVEI} (
            id SERIAL PRIMARY KEY, "Waktu" TIMESTAMP NOT NULL,
            "Rating" INTEGER NOT NULL CHECK ("Rating" BETWEEN 1 AND 5),
            "Ulasan" TEXT, "Kategori_Pengunjung" TEXT)""",
        f"ALTER TABLE {TABEL_SURVEI} ENABLE ROW LEVEL SECURITY",
    ],
    "pengaturan": [
        f"""CREATE TABLE IF NOT EXISTS {TABEL_PENGATURAN} (
            kunci TEXT PRIMARY KEY, nilai TEXT NOT NULL, diubah_oleh TEXT, waktu TIMESTAMP)""",
        f"ALTER TABLE {TABEL_PENGATURAN} ENABLE ROW LEVEL SECURITY",
    ],
}


def _url_database() -> str:
    """DATABASE_URL dari st.secrets ('' bila belum diatur)."""
    try:
        return str(st.secrets.get("DATABASE_URL", "") or "").strip()
    except Exception:   # secrets.toml belum dibuat: Streamlit melempar galat, bukan mengembalikan nilai kosong
        return ""


@st.cache_resource(show_spinner=False)
def _buat_mesin(url: str):
    """Engine SQLAlchemy untuk satu URL. URL menjadi kunci cache, jadi mengganti DATABASE_URL (mis. kata sandi baru) otomatis membuat engine baru."""
    if url.startswith(("postgres://", "postgresql://")):
        # Awalan lama "postgres://" diubah menjadi postgresql. Drivernya ditulis eksplisit (psycopg2, sesuai requirements.txt)
        # karena SQLAlchemy versi terbaru memakai psycopg3 bila driver tidak disebut, dan itu tidak ikut terpasang.
        url = "postgresql+psycopg2://" + url.split("://", 1)[1]
    return create_engine(url, pool_pre_ping=True, connect_args={"connect_timeout": 10})


def koneksi_db():
    """
    Engine SQLAlchemy ke PostgreSQL (Supabase), dipakai ulang oleh semua sesi selama DATABASE_URL tidak berubah.
    Alamat database dibaca dari st.secrets["DATABASE_URL"] dan tidak pernah ditulis di kode.
    Mengembalikan None bila DATABASE_URL belum diatur atau library sqlalchemy belum terpasang (aplikasi memakai CSV).
    """
    url = _url_database()
    if not url or create_engine is None:
        return None
    return _buat_mesin(url)


@st.cache_resource(show_spinner=False)
def _status_db() -> dict:
    """Catatan bersama semua sesi: apakah tabel sudah dipastikan ada, dan kapan database boleh dicoba lagi setelah gagal."""
    return {"tabel_siap": False, "gagal_hingga": 0.0, "pesan": "", "fitur": {}}


def _samarkan(galat: Exception) -> str:
    """Pesan galat satu baris, tanpa URL dan kata sandi database, aman ditampilkan di layar."""
    pesan = " ".join(str(getattr(galat, "orig", None) or galat).split())
    try:
        url = str(st.secrets.get("DATABASE_URL", "") or "")
        sandi = urlsplit(url).password or ""
    except Exception:
        url, sandi = "", ""
    if url:
        pesan = pesan.replace(url, "***")
    for rahasia in {sandi, unquote(sandi)}:
        if len(rahasia) >= 4:   # sandi terlalu pendek justru merusak kata biasa pada pesan
            pesan = pesan.replace(rahasia, "***")
    return pesan[:200] + ("…" if len(pesan) > 200 else "")


def _petunjuk_galat(galat: Exception) -> str:
    """Satu kalimat saran perbaikan untuk galat koneksi yang paling sering (kosong bila tidak dikenali)."""
    teks = " ".join(str(getattr(galat, "orig", None) or galat).split()).lower()
    if "password authentication failed" in teks:
        return ("Kata sandi di DATABASE_URL tidak cocok dengan kata sandi database. Salin ulang dari Supabase > Connect "
                "(atau Database Settings > Reset database password), perbarui secrets.toml, lalu muat ulang halaman.")
    if "tenant or user not found" in teks:
        return "Untuk pooler Supabase, nama pengguna harus berbentuk postgres.<ID proyek>. Salin ulang URL dari Supabase > Connect."
    if "could not translate host name" in teks or "name or service not known" in teks or "getaddrinfo" in teks:
        return "Alamat host tidak ditemukan. Periksa penulisan host di DATABASE_URL dan sambungan internet."
    if "timeout expired" in teks or "timed out" in teks or "network is unreachable" in teks:
        return "Database tidak terjangkau dari jaringan ini. Periksa internet, atau pakai alamat pooler dari Supabase > Connect."
    if "connection refused" in teks:
        return "Server database tidak menjawab di host dan port itu. Pastikan database berjalan dan port-nya benar."
    return ""


def _catat_gagal(galat: Exception) -> str:
    """Mencatat kegagalan database: tidak dicoba lagi selama JEDA_ULANG_DB detik. Mengembalikan pesan singkat."""
    status = _status_db()
    status["gagal_hingga"] = time.time() + JEDA_ULANG_DB
    status["tabel_siap"] = False   # saat pulih, keberadaan tabel diperiksa ulang
    petunjuk = _petunjuk_galat(galat)
    status["pesan"] = f"{type(galat).__name__}: {_samarkan(galat)}" + (f" Saran: {petunjuk}" if petunjuk else "")
    return status["pesan"]


def sambungan_db():
    """
    Mengembalikan (engine, alasan). engine None berarti data memakai CSV lokal: alasan kosong bila DATABASE_URL memang
    belum diatur, atau berisi pesan singkat bila database sudah diatur tetapi tidak terjangkau.
    Tabel kunjungan_petugas dibuat otomatis bila belum ada.
    """
    status = _status_db()
    sidik = hashlib.sha256(_url_database().encode("utf-8")).hexdigest()[:16]
    if status.get("url_sidik") != sidik:   # DATABASE_URL baru atau diganti (mis. kata sandi diperbarui): jangan menunggu jeda, coba lagi sekarang
        status.update(url_sidik=sidik, gagal_hingga=0.0, tabel_siap=False, fitur={}, pesan="")
    if time.time() < status["gagal_hingga"]:   # baru gagal: jangan menunggu timeout lagi pada setiap klik
        return None, status["pesan"]
    try:
        mesin = koneksi_db()
        if mesin is not None and not status["tabel_siap"]:
            with mesin.begin() as sambung:
                if sambung.execute(sql_text(f"SELECT to_regclass('{TABEL_PETUGAS}')")).scalar() is None:
                    sambung.execute(sql_text(SQL_BUAT_TABEL))
                    sambung.execute(sql_text(SQL_AMANKAN))
            for nama, perintah in SQL_TAMBAHAN.items():   # tiap kelompok dalam transaksinya sendiri
                try:
                    with mesin.begin() as sambung:
                        for sql in perintah:
                            sambung.execute(sql_text(sql))
                    status["fitur"][nama] = True
                except Exception:   # noqa: BLE001 - fitur tambahan boleh nonaktif tanpa menghentikan aplikasi
                    status["fitur"][nama] = False
            status["tabel_siap"] = True
    except Exception as galat:   # URL salah, kata sandi salah, internet putus, driver belum terpasang, dan sebagainya
        return None, _catat_gagal(galat)
    return mesin, ""


def mesin_fitur(nama: str):
    """Engine bila database terhubung DAN tabel/kolom untuk fitur `nama` (audit, survei, pengaturan) siap; selain itu None."""
    mesin, _ = sambungan_db()
    if mesin is not None and _status_db()["fitur"].get(nama):
        return mesin
    return None


def status_penyimpanan() -> tuple[str, str]:
    """('database' atau 'csv', alasan bila memakai CSV padahal database sudah diatur). Untuk label di layar."""
    mesin, alasan = sambungan_db()
    return ("database" if mesin is not None else "csv"), alasan


@st.cache_data(ttl=TTL_CACHE_DB, show_spinner=False)
def _tabel_dari_db(_mesin) -> pd.DataFrame:
    """
    Seluruh isi tabel kunjungan_petugas (dengan kolom id). Di-cache TTL_CACHE_DB detik agar perpindahan menu tidak
    mengambil ulang data dari Supabase pada setiap klik. Cache dikosongkan otomatis saat ada simpan, ubah, atau hapus.
    Kegagalan membaca tidak di-cache (Streamlit tidak menyimpan hasil yang melempar galat).
    """
    with _mesin.connect() as sambung:
        df = pd.read_sql(sql_text(f"SELECT * FROM {TABEL_PETUGAS} ORDER BY id ASC"), sambung)
    df = df.reindex(columns=KOLOM_DB)
    # Disamakan dengan format CSV (teks) supaya data database dan CSV bisa digabung tanpa konflik tipe
    df["Tanggal"] = pd.to_datetime(df["Tanggal"], errors="coerce").dt.strftime("%Y-%m-%d")
    df["Waktu_Input"] = pd.to_datetime(df["Waktu_Input"], errors="coerce").dt.strftime("%Y-%m-%d %H:%M:%S")
    df["Waktu_Ubah"] = pd.to_datetime(df["Waktu_Ubah"], errors="coerce").dt.strftime("%Y-%m-%d %H:%M:%S")
    return df


def baca_entri_db() -> pd.DataFrame | None:
    """Entri di database lengkap dengan kolom id (untuk edit/hapus). None bila database belum terhubung."""
    mesin, _ = sambungan_db()
    if mesin is None:
        return None
    try:
        return _tabel_dari_db(mesin)
    except Exception as galat:   # noqa: BLE001
        _catat_gagal(galat)
        return None


def baca_input_petugas(lengkap: bool = False, tanpa_impor: bool = False) -> pd.DataFrame:
    """
    Membaca semua data yang diinput petugas lewat form.
    Sumber: tabel kunjungan_petugas di PostgreSQL (bila DATABASE_URL diatur dan terjangkau), ditambah file CSV lokal
    (data yang tersimpan saat database belum diatur atau terputus) dan cadangan di session_state bila file tidak
    bisa ditulis (misalnya server hosting yang read-only). Dengan lengkap=True, hasil TIDAK dibersihkan dan masih memuat
    kolom Dicatat_Oleh serta Waktu_Input (dipakai untuk menghitung entri per petugas). Dengan tanpa_impor=True, baris hasil impor
    berkas Excel/CSV (Dicatat_Oleh diawali 'impor:') dibuang, sehingga tersisa entri petugas saja.
    """
    bagian = []
    mesin, _ = sambungan_db()
    if mesin is not None:
        try:
            dari_db = _tabel_dari_db(mesin)
            if not dari_db.empty:
                bagian.append(dari_db)
        except Exception as galat:   # koneksi putus saat membaca: tampilkan sisa sumber, coba database lagi nanti
            _catat_gagal(galat)
    if FILE_INPUT.exists():
        try:
            bagian.append(pd.read_csv(FILE_INPUT))
        except (OSError, pd.errors.ParserError, pd.errors.EmptyDataError):
            pass
    cache = st.session_state.get("input_cache", [])
    if cache:
        bagian.append(pd.DataFrame(cache))
    if not bagian:
        return pd.DataFrame(columns=KOLOM_LENGKAP if lengkap else KOLOM_WAJIB)
    gabung = pd.concat(bagian, ignore_index=True)
    if tanpa_impor:
        gabung = gabung[~_mask_impor(gabung)]
    if lengkap:
        return gabung.reindex(columns=KOLOM_LENGKAP)
    try:
        return bersihkan(gabung)
    except ValueError:
        return pd.DataFrame(columns=KOLOM_WAJIB)


def segarkan_cache_data() -> None:
    """Mengosongkan cache baca database. Dipanggil setelah simpan/ubah/hapus dan oleh tombol Muat ulang data."""
    for fungsi in (_tabel_dari_db, _survei_dari_db, _pengaturan_dari_db, _riwayat_impor_dari_db):
        fungsi.clear()


def simpan_input(baris: dict) -> tuple[bool, str, int | None]:
    """
    Menyimpan satu baris data input petugas. Urutan: (1) tabel kunjungan_petugas di PostgreSQL bila DATABASE_URL diatur
    dan terjangkau, (2) file CSV lokal FILE_INPUT, (3) session_state bila file pun tidak bisa ditulis.
    Mengembalikan (aman, pesan, id). aman bernilai False bila data hanya ada di cadangan darurat: database yang sudah
    diatur tidak terjangkau, atau data hanya hidup selama sesi ini. id adalah nomor baris di database (dipakai pada
    struk), None bila data tidak masuk database.
    """
    mesin, alasan = sambungan_db()
    if mesin is not None:
        try:
            with mesin.begin() as sambung:   # satu transaksi: masuk seluruhnya atau tidak sama sekali
                nomor = sambung.execute(sql_text(SQL_SIMPAN + " RETURNING id"), baris).scalar()
            segarkan_cache_data()   # data baru langsung terlihat di semua menu, tanpa menunggu TTL
            return True, "Tersimpan permanen di database PostgreSQL.", int(nomor)
        except Exception as galat:
            alasan = _catat_gagal(galat)
    catatan = f" Database belum bisa dipakai ({alasan})." if alasan else ""
    try:
        with _kunci_csv():   # bergiliran dengan impor berkas yang menulis ulang file ini
            pd.DataFrame([baris]).to_csv(FILE_INPUT, mode="a", header=not FILE_INPUT.exists(), index=False, encoding="utf-8")
        if alasan:
            return False, f"Disimpan sementara di {FILE_INPUT.name}.{catatan} Kirim ke database lewat Pengaturan > Kelola Data setelah pulih.", None
        return True, f"Tersimpan di {FILE_INPUT.name}", None
    except OSError:
        st.session_state.setdefault("input_cache", []).append(baris)
        return False, "Server tidak mengizinkan menulis file. Data hanya tersimpan selama sesi ini." + catatan, None


def ubah_entri(perubahan: list[dict], hapus_id: list[int], oleh: str) -> tuple[bool, str]:
    """
    Mengubah dan/atau menghapus entri di database dalam SATU transaksi (semua berhasil atau tidak ada yang berubah).
    `perubahan`: dict berisi id, Tanggal, Kategori_Pengunjung, Saluran_Pemasaran, Asal_Kota, Jumlah_Pengunjung,
    Harga_Tiket_Per_Orang, Tingkat_Kepuasan (Total_Pendapatan dihitung ulang). Kolom audit Diubah_Oleh dan Waktu_Ubah
    diisi bila tersedia.
    """
    mesin, alasan = sambungan_db()
    if mesin is None:
        return False, "Database belum terhubung" + (f" ({alasan})" if alasan else "") + ". Perubahan tidak disimpan."
    audit = bool(_status_db()["fitur"].get("audit"))
    sql_ubah = ('UPDATE ' + TABEL_PETUGAS + ' SET "Tanggal"=:Tanggal, "Kategori_Pengunjung"=:Kategori_Pengunjung, '
                '"Saluran_Pemasaran"=:Saluran_Pemasaran, "Asal_Kota"=:Asal_Kota, "Jumlah_Pengunjung"=:Jumlah_Pengunjung, '
                '"Harga_Tiket_Per_Orang"=:Harga_Tiket_Per_Orang, "Total_Pendapatan"=:Total_Pendapatan, '
                '"Tingkat_Kepuasan"=:Tingkat_Kepuasan'
                + (', "Diubah_Oleh"=:oleh, "Waktu_Ubah"=:waktu' if audit else '') + ' WHERE id=:id')
    waktu = sekarang_wib().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with mesin.begin() as sambung:
            for p in perubahan:
                nilai = dict(p, Total_Pendapatan=int(p["Jumlah_Pengunjung"]) * int(p["Harga_Tiket_Per_Orang"]))
                if audit:
                    nilai.update(oleh=oleh, waktu=waktu)
                sambung.execute(sql_text(sql_ubah), nilai)
            for nomor in hapus_id:
                sambung.execute(sql_text(f"DELETE FROM {TABEL_PETUGAS} WHERE id=:id"), {"id": int(nomor)})
    except Exception as galat:   # noqa: BLE001
        return False, f"Perubahan dibatalkan, tidak ada data yang berubah. {_catat_gagal(galat)}"
    segarkan_cache_data()
    return True, f"{len(perubahan)} entri diperbarui, {len(hapus_id)} entri dihapus."


# ---------- Survei kepuasan pengunjung (formulir publik via QR) ----------
@st.cache_resource(show_spinner=False)
def _jendela_survei() -> list:
    """Waktu kiriman survei dalam 60 detik terakhir, dibagi semua sesi (pembatas laju sederhana)."""
    return []


def survei_diizinkan() -> bool:
    """Pembatas laju gabungan: maksimal MAKS_SURVEI_PER_MENIT kiriman per menit agar form publik tidak bisa membanjiri database."""
    sekarang = time.time()
    jendela = _jendela_survei()
    jendela[:] = [t for t in jendela if sekarang - t < 60]
    if len(jendela) >= MAKS_SURVEI_PER_MENIT:
        return False
    jendela.append(sekarang)
    return True


@st.cache_data(ttl=TTL_CACHE_DB, show_spinner=False)
def _survei_dari_db(_mesin) -> pd.DataFrame:
    with _mesin.connect() as sambung:
        df = pd.read_sql(sql_text(f'SELECT "Waktu", "Rating", "Ulasan", "Kategori_Pengunjung" FROM {TABEL_SURVEI} ORDER BY id ASC'), sambung)
    df["Waktu"] = pd.to_datetime(df["Waktu"], errors="coerce")
    return df


def baca_survei() -> pd.DataFrame:
    """Seluruh jawaban survei (database + file CSV cadangan), dengan kolom Waktu, Rating, Ulasan, Kategori_Pengunjung, Tanggal."""
    bagian = []
    mesin = mesin_fitur("survei")
    if mesin is not None:
        try:
            dari_db = _survei_dari_db(mesin)
            if not dari_db.empty:
                bagian.append(dari_db)
        except Exception as galat:   # noqa: BLE001
            _catat_gagal(galat)
    if FILE_SURVEI.exists():
        try:
            bagian.append(pd.read_csv(FILE_SURVEI).reindex(columns=KOLOM_SURVEI))
        except (OSError, pd.errors.ParserError, pd.errors.EmptyDataError):
            pass
    if not bagian:
        hasil = pd.DataFrame(columns=KOLOM_SURVEI + ["Tanggal"])
        hasil["Waktu"] = pd.to_datetime(hasil["Waktu"])
        hasil["Tanggal"] = pd.to_datetime(hasil["Tanggal"])
        hasil["Rating"] = pd.to_numeric(hasil["Rating"])
        return hasil
    hasil = pd.concat(bagian, ignore_index=True)
    hasil["Waktu"] = pd.to_datetime(hasil["Waktu"], errors="coerce")
    hasil["Rating"] = pd.to_numeric(hasil["Rating"], errors="coerce")
    hasil = hasil.dropna(subset=["Waktu", "Rating"])
    hasil = hasil[hasil["Rating"].between(1, 5)].reset_index(drop=True)
    hasil["Tanggal"] = hasil["Waktu"].dt.normalize()
    return hasil


def simpan_survei(rating: int, ulasan: str, kategori: str | None) -> tuple[bool, str]:
    """
    Menyimpan satu jawaban survei dari pengunjung. Semua masukan divalidasi ulang di sini (form publik tidak bisa dipercaya):
    rating harus 1 sampai 5, ulasan dipangkas dan dirapikan, kategori harus ada di daftar baku. Masuk ke database bila
    tersedia, selain itu ke file CSV lokal.
    """
    if rating not in (1, 2, 3, 4, 5):
        return False, "Nilai bintang harus 1 sampai 5."
    ulasan = " ".join(str(ulasan or "").split())
    ulasan = re.sub(r"(?i)\b(?:https?://|www\.)\S+", "[tautan dihapus]", ulasan)[:MAKS_ULASAN]   # form publik: tautan dibuang agar tidak jadi spam di laporan
    kategori = kategori if kategori in PILIHAN_KATEGORI else None
    baris = {"Waktu": sekarang_wib().strftime("%Y-%m-%d %H:%M:%S"), "Rating": int(rating),
             "Ulasan": ulasan or None, "Kategori_Pengunjung": kategori}
    mesin = mesin_fitur("survei")
    if mesin is not None:
        try:
            with mesin.begin() as sambung:
                sambung.execute(sql_text(f'INSERT INTO {TABEL_SURVEI} ("Waktu", "Rating", "Ulasan", "Kategori_Pengunjung") '
                                         'VALUES (:Waktu, :Rating, :Ulasan, :Kategori_Pengunjung)'), baris)
            _survei_dari_db.clear()
            return True, "Tersimpan."
        except Exception as galat:   # noqa: BLE001
            _catat_gagal(galat)
    try:
        pd.DataFrame([baris]).to_csv(FILE_SURVEI, mode="a", header=not FILE_SURVEI.exists(), index=False, encoding="utf-8")
        return True, "Tersimpan."
    except OSError:
        return False, "Maaf, jawaban belum bisa disimpan saat ini. Silakan coba lagi nanti."


# ---------- Pengaturan desa: tarif tiket, target bulanan, alamat aplikasi ----------
@st.cache_data(ttl=TTL_CACHE_DB, show_spinner=False)
def _pengaturan_dari_db(_mesin) -> dict:
    with _mesin.connect() as sambung:
        isi = sambung.execute(sql_text(f"SELECT nilai FROM {TABEL_PENGATURAN} WHERE kunci = 'konfigurasi'")).scalar()
    try:
        data = json.loads(isi) if isi else {}
    except ValueError:
        data = {}
    return data if isinstance(data, dict) else {}


def muat_pengaturan() -> dict:
    """
    Pengaturan aktif: {tarif: {kategori: rupiah}, target_bulanan, url_aplikasi, url_google_form, diatur}. Sumber, berurutan:
    database (bila terbaca); file pengaturan_desa.json (antrean lokal: ditulis saat database belum diatur atau sedang putus, jadi
    paling baru); pengaturan terakhir yang berhasil dibaca dari database (hanya saat database putus, agar tautan dan tarif tidak
    mendadak kembali kosong); terakhir nilai bawaan. `diatur` bernilai False selama admin belum pernah menyimpan.
    """
    status = _status_db()
    tersimpan: dict = {}
    db_terbaca = False
    mesin = mesin_fitur("pengaturan")
    if mesin is not None:
        try:
            tersimpan = _pengaturan_dari_db(mesin)
            db_terbaca = True
            if tersimpan:
                status["pengaturan_terakhir"] = tersimpan
        except Exception as galat:   # noqa: BLE001
            _catat_gagal(galat)
    if not tersimpan and FILE_PENGATURAN.exists():
        try:
            baca = json.loads(FILE_PENGATURAN.read_text(encoding="utf-8"))
            tersimpan = baca if isinstance(baca, dict) else {}
        except (OSError, ValueError):
            tersimpan = {}
    if not tersimpan and not db_terbaca:   # database putus dan tidak ada berkas lokal: pakai catatan terakhir yang sehat
        tersimpan = status.get("pengaturan_terakhir") or {}
    hasil = {"tarif": dict(TARIF_BAWAAN), "target_bulanan": 0, "url_aplikasi": "", "url_google_form": "", "diatur": bool(tersimpan)}
    tarif = tersimpan.get("tarif")
    if isinstance(tarif, dict):
        for kategori in PILIHAN_KATEGORI:
            try:
                nilai = int(tarif[kategori])
            except (KeyError, TypeError, ValueError):
                continue
            if nilai >= 0:
                hasil["tarif"][kategori] = nilai
    try:
        hasil["target_bulanan"] = max(int(tersimpan.get("target_bulanan", 0) or 0), 0)
    except (TypeError, ValueError):
        pass
    hasil["url_aplikasi"] = str(tersimpan.get("url_aplikasi", "") or "").strip()
    if not hasil["url_aplikasi"]:
        try:
            hasil["url_aplikasi"] = str(st.secrets.get("APP_URL", "") or "").strip()
        except Exception:   # noqa: BLE001 - secrets.toml belum dibuat
            pass
    if tautan_survei(hasil["url_aplikasi"]) is None:   # nilai rusak (mis. ditulis manual ke tabel) tidak dipakai
        hasil["url_aplikasi"] = ""
    form = tautan_google_form(str(tersimpan.get("url_google_form", "") or ""))   # tautan form dipakai apa adanya; yang rusak dibuang
    hasil["url_google_form"] = form or ""
    return hasil


def simpan_pengaturan(tarif: dict, target_bulanan: int, url_aplikasi: str, oleh: str,
                      url_google_form: str | None = None) -> tuple[bool, str]:
    """
    Menyimpan pengaturan desa ke database (bila siap), selain itu ke file pengaturan_desa.json di samping app.py.
    File itu adalah antrean lokal: begitu database terhubung, sinkron_otomatis() mengirimnya bila lebih baru dari isi database
    (kirim_pengaturan_lokal). Simpan yang berhasil ke database menghapus file lama, jadi file hanya ada selama ada yang tertunda.
    `url_google_form=None` berarti tautan Google Form yang sudah tersimpan dibiarkan; string kosong menghapusnya.
    """
    if url_google_form is None:
        url_google_form = muat_pengaturan()["url_google_form"]
    nilai = {"tarif": {k: int(v) for k, v in tarif.items()}, "target_bulanan": int(target_bulanan),
             "url_aplikasi": url_aplikasi.strip(), "url_google_form": url_google_form.strip()}
    isi = json.dumps(nilai, ensure_ascii=False)
    mesin = mesin_fitur("pengaturan")
    if mesin is not None:
        try:
            with mesin.begin() as sambung:
                sambung.execute(sql_text(
                    f"INSERT INTO {TABEL_PENGATURAN} (kunci, nilai, diubah_oleh, waktu) VALUES ('konfigurasi', :nilai, :oleh, :waktu) "
                    "ON CONFLICT (kunci) DO UPDATE SET nilai = EXCLUDED.nilai, diubah_oleh = EXCLUDED.diubah_oleh, waktu = EXCLUDED.waktu"),
                    {"nilai": isi, "oleh": oleh, "waktu": sekarang_wib().strftime("%Y-%m-%d %H:%M:%S")})
            _pengaturan_dari_db.clear()
            _status_db()["pengaturan_terakhir"] = nilai
            try:
                FILE_PENGATURAN.unlink(missing_ok=True)   # database kini yang terbaru; berkas lama jangan sampai menimpanya kelak
            except OSError:
                pass
            return True, "Pengaturan tersimpan di database."
        except Exception as galat:   # noqa: BLE001
            _catat_gagal(galat)
    try:
        FILE_PENGATURAN.write_text(isi, encoding="utf-8")
        _pengaturan_dari_db.clear()
        _, alasan = sambungan_db()
        if alasan:   # database sudah diatur tetapi sedang tidak terjangkau
            return True, (f"Database belum terjangkau, jadi pengaturan disimpan di file {FILE_PENGATURAN.name} (lokal) dan akan dikirim "
                          "otomatis ke database begitu tersambung.")
        return True, f"Pengaturan tersimpan di file {FILE_PENGATURAN.name} (lokal)."
    except OSError:
        return False, "Pengaturan tidak bisa disimpan: server tidak mengizinkan menulis file."


# ---------- Simpan otomatis ke database: impor berkas Excel/CSV dan sinkron CSV lokal ----------
# Semua data yang masuk lewat berkas disimpan permanen di tabel kunjungan_petugas (tanpa perubahan skema). Baris hasil impor ditandai
# "impor:<nama berkas>" di kolom Dicatat_Oleh, sehingga bisa dilihat dan dihapus per berkas. Semua proses aman diulang: tidak ada data ganda.
def _galat_koneksi(galat: Exception) -> bool:
    """True bila galat berarti database tidak terjangkau (bukan sekadar data yang ditolak aturan tabel)."""
    return bool({"OperationalError", "InterfaceError", "TimeoutError", "ConnectionError"} & {k.__name__ for k in type(galat).__mro__})


def _mask_impor(df: pd.DataFrame) -> pd.Series:
    """Penanda baris hasil impor berkas (kolom Dicatat_Oleh diawali 'impor:')."""
    if "Dicatat_Oleh" not in df.columns:
        return pd.Series(False, index=df.index)
    return df["Dicatat_Oleh"].fillna("").astype(str).str.startswith(AWALAN_IMPOR)


def _norm_baris(kolom: list[str], nilai: tuple) -> tuple:
    """Bentuk baku satu baris untuk dibandingkan antara berkas dan database (tanggal, angka, dan teks disamakan)."""
    hasil = []
    for k, v in zip(kolom, nilai):
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            hasil.append(None)
        elif k == "Tanggal":
            hasil.append(pd.Timestamp(v).strftime("%Y-%m-%d"))
        elif k in ("Waktu_Input", "Waktu"):
            hasil.append(pd.Timestamp(v).strftime("%Y-%m-%d %H:%M:%S"))
        elif k in ("Jumlah_Pengunjung", "Harga_Tiket_Per_Orang", "Total_Pendapatan", "Rating"):
            hasil.append(int(round(float(v))))
        elif k == "Tingkat_Kepuasan":
            hasil.append(round(float(v), 3))
        else:
            hasil.append(str(v).strip())
    return tuple(hasil)


def _tulis_massal(sambung, tabel: str, df: pd.DataFrame) -> None:
    """Menulis banyak baris sekaligus (per 1.000 baris) di dalam transaksi `sambung`."""
    salin = df.copy()
    if "Tanggal" in salin.columns:
        salin["Tanggal"] = pd.to_datetime(salin["Tanggal"]).dt.date
    for k in ("Waktu_Input", "Waktu"):
        if k in salin.columns:
            salin[k] = pd.to_datetime(salin[k], errors="coerce")
    salin.to_sql(tabel, sambung, if_exists="append", index=False, method="multi", chunksize=1000)


def _baris_baru(df: pd.DataFrame, kolom_kunci: list[str], ada: Counter) -> np.ndarray:
    """Penanda (True/False per baris) baris `df` yang BELUM ada: selisih multiset terhadap hitungan `ada`, yang dikurangi di tempat."""
    baru = []
    for k in (_norm_baris(kolom_kunci, b) for b in df[kolom_kunci].itertuples(index=False, name=None)):
        if ada[k] > 0:
            ada[k] -= 1
            baru.append(False)
        else:
            baru.append(True)
    return np.array(baru, dtype=bool)


def _sisipkan_baru(sambung, tabel: str, df: pd.DataFrame, kolom_kunci: list[str], sql_ada: str, param: dict) -> tuple[int, int]:
    """
    Menambahkan HANYA baris `df` yang belum ada di database. Perbandingan berupa selisih multiset atas `kolom_kunci` terhadap baris
    yang dikembalikan `sql_ada`: baris kembar yang memang tercatat dua kali tetap masuk dua kali, tetapi pengiriman ulang berkas yang sama
    tidak menambah apa pun. Mengembalikan (jumlah ditambahkan, jumlah yang sudah ada).
    """
    ada = Counter(_norm_baris(kolom_kunci, tuple(b)) for b in sambung.execute(sql_text(sql_ada), param))
    tambah = df[_baris_baru(df, kolom_kunci, ada)]
    if not tambah.empty:
        _tulis_massal(sambung, tabel, tambah)
    return len(tambah), len(df) - len(tambah)


def _kunci_sinkron(sambung) -> None:
    """Kunci penasihat tingkat transaksi: dua sesi yang mengimpor atau menyinkronkan bersamaan dibuat bergiliran, bukan berebut."""
    sambung.execute(sql_text("SELECT pg_advisory_xact_lock(hashtext('bejijong_impor_sinkron'))"))


def _impor_tercatat(sambung) -> dict:
    """Daftar {nama berkas: sha256} berkas bawaan proyek yang pernah diimpor otomatis (penanda agar tidak diimpor ulang)."""
    isi = sambung.execute(sql_text(f"SELECT nilai FROM {TABEL_PENGATURAN} WHERE kunci = :k"), {"k": KUNCI_IMPOR}).scalar()
    try:
        data = json.loads(isi) if isi else {}
    except ValueError:
        data = {}
    return data if isinstance(data, dict) else {}


def _catat_sidik(sambung, nama: str, sidik: str, oleh: str, waktu: str) -> None:
    tercatat = _impor_tercatat(sambung)
    tercatat[nama] = sidik
    sambung.execute(sql_text(
        f"INSERT INTO {TABEL_PENGATURAN} (kunci, nilai, diubah_oleh, waktu) VALUES (:k, :nilai, :oleh, :waktu) "
        "ON CONFLICT (kunci) DO UPDATE SET nilai = EXCLUDED.nilai, diubah_oleh = EXCLUDED.diubah_oleh, waktu = EXCLUDED.waktu"),
        {"k": KUNCI_IMPOR, "nilai": json.dumps(tercatat, ensure_ascii=False), "oleh": oleh, "waktu": waktu})


def impor_ke_database(sumber: str, df: pd.DataFrame, oleh: str, sidik: str | None = None) -> dict:
    """
    Menyimpan baris hasil baca berkas (keluaran baca_data_bersih) secara permanen ke tabel kunjungan_petugas.
    Baris diberi penanda sumber "impor:<sumber>" di kolom Dicatat_Oleh. Berkas bernama sama yang diunggah ulang hanya menambah baris
    yang belum ada (dibandingkan per tanggal, kategori, saluran, kota, jumlah, harga, dan total). Seluruhnya satu transaksi: masuk
    semua atau tidak sama sekali. `sidik` (sha256 isi berkas) dicatat di tabel pengaturan_desa dalam transaksi yang sama, agar berkas
    bawaan proyek tidak diimpor ulang setelah datanya sengaja dihapus admin.
    Mengembalikan {"ok", "baru", "ada", "catatan", "pesan"}.
    """
    mesin, alasan = sambungan_db()
    if mesin is None:
        return {"ok": False, "baru": 0, "ada": 0, "catatan": [], "pesan": "Database belum terhubung" + (f" ({alasan})" if alasan else "") + "."}
    layak, catatan = _layakkan(df)
    if layak.empty:
        return {"ok": False, "baru": 0, "ada": 0, "catatan": catatan, "pesan": "Tidak ada baris yang layak disimpan. " + "; ".join(catatan)}
    tag = (AWALAN_IMPOR + sumber.strip())[:200]
    kunci = KOLOM_WAJIB[:7]
    kolom_sql = ", ".join(f'"{k}"' for k in kunci)
    sekarang = sekarang_wib()
    layak["Dicatat_Oleh"] = tag
    layak["Waktu_Input"] = pd.Timestamp(sekarang.replace(tzinfo=None))
    try:
        with mesin.begin() as sambung:
            _kunci_sinkron(sambung)
            baru, ada = _sisipkan_baru(sambung, TABEL_PETUGAS, layak[KOLOM_LENGKAP], kunci,
                                       f'SELECT {kolom_sql} FROM {TABEL_PETUGAS} WHERE "Dicatat_Oleh" = :s', {"s": tag})
            if sidik and _status_db()["fitur"].get("pengaturan"):
                _catat_sidik(sambung, sumber.strip(), sidik, oleh, sekarang.strftime("%Y-%m-%d %H:%M:%S"))
    except Exception as galat:   # noqa: BLE001
        if _galat_koneksi(galat):
            _catat_gagal(galat)
        return {"ok": False, "baru": 0, "ada": 0, "catatan": catatan, "tempat": "database", "koneksi": _galat_koneksi(galat),
                "pesan": f"Penyimpanan dibatalkan, tidak ada data yang berubah. {type(galat).__name__}: {_samarkan(galat)}"}
    segarkan_cache_data()
    return {"ok": True, "baru": baru, "ada": ada, "catatan": catatan, "pesan": "", "tempat": "database"}


# ---- Mode tanpa database: berkas yang diunggah disimpan permanen di file CSV lokal (lalu dikirim otomatis ke database begitu tersedia)
@st.cache_resource(show_spinner=False)
def _kunci_csv() -> threading.RLock:
    """Satu kunci untuk semua penulisan data_input_petugas.csv di proses ini (impor berkas, hapus per berkas, simpan input)."""
    return threading.RLock()


def _tulis_csv_atomik(df: pd.DataFrame, berkas: Path) -> None:
    """Menulis CSV lewat berkas sementara lalu menggantikan yang lama sekaligus, jadi tidak pernah tersisa file setengah tertulis."""
    sementara = berkas.with_name(berkas.name + ".tmp")
    df.to_csv(sementara, index=False, encoding="utf-8")
    sementara.replace(berkas)


def _baca_csv_petugas() -> pd.DataFrame:
    """Isi data_input_petugas.csv dengan kolom lengkap; kosong bila file belum ada. Galat baca lain diteruskan ke pemanggil."""
    try:
        return pd.read_csv(FILE_INPUT).reindex(columns=KOLOM_LENGKAP)
    except (FileNotFoundError, pd.errors.EmptyDataError):
        return pd.DataFrame(columns=KOLOM_LENGKAP)


def _sidik_lokal() -> dict:
    """{nama berkas: sha256} berkas bawaan proyek yang sudah diimpor otomatis ke CSV lokal (padanan KUNCI_IMPOR di database)."""
    try:
        data = json.loads(FILE_IMPOR_LOKAL.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def _catat_sidik_lokal(nama: str, sidik: str) -> None:
    data = _sidik_lokal()
    data[nama] = sidik
    try:
        FILE_IMPOR_LOKAL.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass   # tidak bisa menulis: impor otomatis berikutnya hanya menambah baris yang belum ada, jadi tidak ada data ganda


def impor_ke_csv_lokal(sumber: str, df: pd.DataFrame, oleh: str, sidik: str | None = None) -> dict:
    """
    Seperti impor_ke_database(), tetapi menyimpan ke data_input_petugas.csv di samping app.py. Dipakai saat database belum diatur atau sedang
    terputus. Aturan sama: penanda "impor:<sumber>", berkas bernama sama hanya menambah baris yang belum ada, baris yang melanggar aturan
    tabel dilewati. Isi CSV ini dikirim otomatis ke database begitu terhubung (sinkron_csv_lokal), juga tanpa data ganda.
    """
    layak, catatan = _layakkan(df)
    gagal = {"ok": False, "baru": 0, "ada": 0, "catatan": catatan, "tempat": "lokal", "koneksi": False}
    if layak.empty:
        return dict(gagal, pesan="Tidak ada baris yang layak disimpan. " + "; ".join(catatan))
    tag = (AWALAN_IMPOR + sumber.strip())[:200]
    kunci = KOLOM_WAJIB[:7]
    layak["Dicatat_Oleh"] = tag
    layak["Waktu_Input"] = pd.Timestamp(sekarang_wib())
    try:
        with _kunci_csv():
            lama = _baca_csv_petugas()
            punya_tag = lama[lama["Dicatat_Oleh"].astype(str) == tag]
            ada = Counter(_norm_baris(kunci, tuple(b)) for b in punya_tag[kunci].itertuples(index=False, name=None))
            tambah = layak[_baris_baru(layak, kunci, ada)][KOLOM_LENGKAP].copy()
            if not tambah.empty:
                tambah["Tanggal"] = pd.to_datetime(tambah["Tanggal"]).dt.strftime("%Y-%m-%d")
                tambah["Waktu_Input"] = pd.to_datetime(tambah["Waktu_Input"]).dt.strftime("%Y-%m-%d %H:%M:%S")
                _tulis_csv_atomik(tambah if lama.empty else pd.concat([lama, tambah], ignore_index=True), FILE_INPUT)
        if sidik:
            _catat_sidik_lokal(sumber.strip(), sidik)
    except (OSError, pd.errors.ParserError) as galat:
        return dict(gagal, pesan=f"{FILE_INPUT.name} tidak bisa ditulis atau dibaca ({galat}). Bila server hanya-baca, isi DATABASE_URL agar data tersimpan di database.")
    return {"ok": True, "baru": len(tambah), "ada": len(layak) - len(tambah), "catatan": catatan, "pesan": "", "tempat": "lokal"}


def simpan_impor(sumber: str, df: pd.DataFrame, oleh: str, sidik: str | None = None) -> dict:
    """
    Menyimpan PERMANEN hasil baca berkas: ke database bila terhubung; bila tidak (belum diatur atau sedang terputus), ke file CSV lokal
    yang otomatis dikirim ke database begitu tersedia. Data yang ditolak aturan tabel tidak dialihkan ke CSV, hanya dilaporkan.
    Hasil memuat "tempat" ("database" atau "lokal") dan, untuk lokal, "alasan_db" bila database sudah diatur tetapi tidak terjangkau.
    """
    mesin, alasan = sambungan_db()
    if mesin is not None:
        hasil = impor_ke_database(sumber, df, oleh, sidik)
        if hasil["ok"] or not hasil.get("koneksi"):
            return hasil
        alasan = hasil["pesan"]   # koneksi putus saat menyimpan: simpan lokal dulu, dikirim setelah database pulih
    hasil = impor_ke_csv_lokal(sumber, df, oleh, sidik)
    hasil["alasan_db"] = alasan
    return hasil


def _hapus_impor_csv(sumber: str) -> int:
    """Menghapus semua baris satu berkas impor dari data_input_petugas.csv. Mengembalikan jumlah baris yang dihapus."""
    with _kunci_csv():
        try:
            lama = pd.read_csv(FILE_INPUT)
        except (FileNotFoundError, pd.errors.EmptyDataError):
            return 0
        if "Dicatat_Oleh" not in lama.columns:
            return 0
        sisa = lama[lama["Dicatat_Oleh"].astype(str) != sumber]
        n = len(lama) - len(sisa)
        if n:
            if sisa.empty:
                FILE_INPUT.unlink()
            else:
                _tulis_csv_atomik(sisa, FILE_INPUT)
        return n


def _riwayat_impor_lokal() -> pd.DataFrame:
    """Padanan _riwayat_impor_dari_db() untuk berkas impor yang tersimpan di CSV lokal."""
    kolom = ["Sumber", "Baris", "Pengunjung", "Dari", "Sampai", "Diimpor"]
    try:
        mentah = _baca_csv_petugas()
    except (OSError, pd.errors.ParserError):
        return pd.DataFrame(columns=kolom)
    impor = mentah[_mask_impor(mentah)].copy()
    if impor.empty:
        return pd.DataFrame(columns=kolom)
    impor["Tanggal"] = pd.to_datetime(impor["Tanggal"], errors="coerce")
    impor["Waktu_Input"] = pd.to_datetime(impor["Waktu_Input"], errors="coerce")
    impor["Jumlah_Pengunjung"] = pd.to_numeric(impor["Jumlah_Pengunjung"], errors="coerce").fillna(0)
    rekap = impor.groupby("Dicatat_Oleh").agg(Baris=("Dicatat_Oleh", "size"), Pengunjung=("Jumlah_Pengunjung", "sum"),
                                              Dari=("Tanggal", "min"), Sampai=("Tanggal", "max"), Diimpor=("Waktu_Input", "max"))
    return rekap.reset_index().rename(columns={"Dicatat_Oleh": "Sumber"}).sort_values("Diimpor", ascending=False)[kolom]


def pesan_impor(nama: str, hasil: dict) -> str:
    """Kalimat ringkas hasil impor untuk notifikasi, menyebut tempat penyimpanannya (database atau file CSV lokal)."""
    lokal = hasil.get("tempat") == "lokal"
    tempat = f"file {FILE_INPUT.name} (otomatis dikirim ke database begitu terhubung)" if lokal else "database"
    if hasil["baru"]:
        teks = f"{nama}: {angka_id(hasil['baru'])} baris tersimpan permanen di {tempat}"
        teks += f" ({angka_id(hasil['ada'])} baris sudah ada, tidak digandakan)." if hasil["ada"] else "."
    else:
        teks = f"{nama}: seluruh {angka_id(hasil['ada'])} baris sudah ada di {'file lokal' if lokal else 'database'}, tidak ada yang ditambahkan."
    if lokal and hasil.get("alasan_db"):
        teks += " Database belum bisa dipakai saat ini."
    return teks


@st.cache_data(ttl=TTL_CACHE_DB, show_spinner=False)
def _riwayat_impor_dari_db(_mesin) -> pd.DataFrame:
    """Ringkasan per berkas impor: jumlah baris, total pengunjung, rentang tanggal data, dan waktu impor terakhir."""
    sql = (f'SELECT "Dicatat_Oleh" AS "Sumber", COUNT(*) AS "Baris", SUM("Jumlah_Pengunjung") AS "Pengunjung", '
           f'MIN("Tanggal") AS "Dari", MAX("Tanggal") AS "Sampai", MAX("Waktu_Input") AS "Diimpor" '
           f'FROM {TABEL_PETUGAS} WHERE "Dicatat_Oleh" LIKE :pola GROUP BY "Dicatat_Oleh" ORDER BY MAX("Waktu_Input") DESC')
    with _mesin.connect() as sambung:
        return pd.read_sql(sql_text(sql), sambung, params={"pola": AWALAN_IMPOR + "%"})


def impor_otomatis_proyek() -> list[str]:
    """
    Memasukkan berkas data bawaan proyek ke penyimpanan permanen otomatis: semua Excel/CSV di folder data_masuk/ (dan contoh/sample_desa_wisata.xlsx hanya bila IMPOR_SAMPEL_OTOMATIS=True).
    Tujuannya database bila terhubung, atau data_input_petugas.csv bila database belum diatur. Tiap berkas (menurut nama + sha256 isinya)
    diimpor SEKALI. Penandanya di tabel pengaturan_desa (atau impor_tercatat.json tanpa database), jadi menghapus datanya tidak
    membuatnya muncul lagi, sedangkan berkas yang isinya berubah diimpor lagi (hanya baris barunya).
    Dipanggil dari main(); murah bila tidak ada yang berubah. Mengembalikan pesan untuk notifikasi.
    """
    if not IMPOR_OTOMATIS_BERKAS:
        return []
    status = _status_db()
    if time.time() < status.get("impor_hingga", 0.0):
        return []
    kandidat = [FILE_SAMPEL] if (IMPOR_SAMPEL_OTOMATIS and FILE_SAMPEL.is_file()) else []
    try:
        if FOLDER_MASUK.is_dir():
            kandidat += sorted(p for p in FOLDER_MASUK.iterdir()
                               if p.is_file() and p.suffix.lower() in EKSTENSI_DATA and not p.name.startswith(("~", ".")))
        tanda = tuple((p.name, p.stat().st_size, p.stat().st_mtime_ns) for p in kandidat)
    except OSError:
        return []
    if not kandidat or status.get("impor_tanda") == tanda:   # tidak ada berkas, atau sama persis dengan yang sudah diperiksa
        return []
    mesin_db, alasan_db = sambungan_db()
    if mesin_db is None:
        if alasan_db:   # database sudah diatur tetapi sedang tidak terjangkau: tunggu pulih, jangan menumpuk data di file lokal
            return []
        sudah = _sidik_lokal()   # tanpa database: penanda 'sudah diimpor' disimpan di file lokal, datanya di CSV lokal
    else:
        mesin = mesin_fitur("pengaturan")   # penanda 'sudah diimpor' disimpan di sana; tanpa itu impor otomatis akan berulang
        if mesin is None:
            status["impor_galat"] = {"(sistem)": "Impor otomatis butuh tabel pengaturan_desa di database."}
            return []
        try:
            with mesin.connect() as sambung:
                sudah = {**_sidik_lokal(), **_impor_tercatat(sambung)}   # penanda lokal ikut dihormati, mis. data sampel yang sengaja dihapus
        except Exception as galat:   # noqa: BLE001
            if _galat_koneksi(galat):
                _catat_gagal(galat)
            status["impor_hingga"] = time.time() + JEDA_SINKRON
            return []
    pesan, galat_berkas = [], {}
    for berkas in kandidat:
        try:
            isi = berkas.read_bytes()
        except OSError as galat:
            galat_berkas[berkas.name] = f"tidak bisa dibaca ({galat})"
            continue
        sidik = hashlib.sha256(isi).hexdigest()
        if sudah.get(berkas.name) == sidik:
            continue
        try:
            df, _ = baca_data_bersih(berkas.name, isi)
        except ValueError as galat:
            galat_berkas[berkas.name] = str(galat)
            continue
        hasil = simpan_impor(berkas.name, df, "impor otomatis", sidik)
        if not hasil["ok"]:
            status["impor_hingga"] = time.time() + JEDA_SINKRON   # coba lagi nanti; tanda tidak disimpan agar pemeriksaan diulang
            galat_berkas[berkas.name] = hasil["pesan"]
            status["impor_galat"] = galat_berkas
            return pesan
        pesan.append(pesan_impor(berkas.name, hasil))
        catat_aktivitas(f"Impor otomatis berkas proyek: {berkas.name} (+{hasil['baru']} baris)")
    status["impor_galat"] = galat_berkas
    status["impor_tanda"] = tanda
    return pesan


def _arsipkan_csv(berkas: Path, awal: tuple[int, int]) -> str | None:
    """Memindahkan CSV yang sudah masuk ke database menjadi arsip bertanda waktu, hanya bila isinya tidak berubah sejak dibaca."""
    try:
        akhir = berkas.stat()
        if (akhir.st_size, akhir.st_mtime_ns) != awal:
            return None   # ada baris baru yang masuk saat proses berjalan: biarkan, putaran berikutnya menambahkan yang baru saja
        arsip = berkas.with_name(f"{berkas.stem}_terkirim_{sekarang_wib():%Y%m%d_%H%M%S}.csv")
        berkas.replace(arsip)
        return arsip.name
    except OSError:
        return None


def kirim_csv_petugas(mesin) -> dict:
    """
    Memindahkan isi data_input_petugas.csv ke tabel kunjungan_petugas dalam satu transaksi, tanpa data ganda bila diulang, lalu
    mengarsipkan file asli apa adanya (baris yang tidak valid tetap tersimpan di arsip). Mengembalikan {"ok", "masuk", "ada", "dilewati", "arsip", "pesan"}.
    """
    hasil = {"ok": True, "masuk": 0, "ada": 0, "dilewati": 0, "arsip": None, "pesan": ""}
    try:
        stat = FILE_INPUT.stat()
        mentah = pd.read_csv(FILE_INPUT)
    except FileNotFoundError:
        return hasil
    except pd.errors.EmptyDataError:
        FILE_INPUT.unlink(missing_ok=True)
        return hasil
    except (OSError, pd.errors.ParserError) as galat:
        return dict(hasil, ok=False, pesan=f"{FILE_INPUT.name} tidak bisa dibaca ({galat}).")
    try:
        layak, _ = _layakkan(bersihkan(mentah.reindex(columns=KOLOM_LENGKAP), lengkap=True))
    except ValueError:
        layak = pd.DataFrame(columns=KOLOM_LENGKAP)
    hasil["dilewati"] = len(mentah) - len(layak)
    try:
        with mesin.begin() as sambung:
            if not layak.empty:
                _kunci_sinkron(sambung)
                dari_impor = _mask_impor(layak)
                biasa = layak[~dari_impor]   # entri petugas: dibandingkan dengan seluruh kolom (termasuk waktu input)
                if not biasa.empty:
                    awal, akhir = biasa["Tanggal"].min().date(), biasa["Tanggal"].max().date()
                    m, a = _sisipkan_baru(
                        sambung, TABEL_PETUGAS, biasa[KOLOM_LENGKAP], KOLOM_LENGKAP,
                        "SELECT " + ", ".join(f'"{k}"' for k in KOLOM_LENGKAP) + f' FROM {TABEL_PETUGAS} WHERE "Tanggal" BETWEEN :a AND :b',
                        {"a": awal, "b": akhir})
                    hasil["masuk"] += m
                    hasil["ada"] += a
                for tag, grup in layak[dari_impor].groupby("Dicatat_Oleh"):   # hasil impor berkas: dibandingkan per berkas, seperti impor_ke_database
                    m, a = _sisipkan_baru(
                        sambung, TABEL_PETUGAS, grup[KOLOM_LENGKAP], KOLOM_WAJIB[:7],
                        "SELECT " + ", ".join(f'"{k}"' for k in KOLOM_WAJIB[:7]) + f' FROM {TABEL_PETUGAS} WHERE "Dicatat_Oleh" = :s', {"s": tag})
                    hasil["masuk"] += m
                    hasil["ada"] += a
    except Exception as galat:   # noqa: BLE001
        if _galat_koneksi(galat):
            _catat_gagal(galat)
        return dict(hasil, ok=False, masuk=0, ada=0, pesan=f"Pengiriman data petugas gagal, file CSV tidak diubah. {type(galat).__name__}: {_samarkan(galat)}")
    hasil["arsip"] = _arsipkan_csv(FILE_INPUT, (stat.st_size, stat.st_mtime_ns))
    segarkan_cache_data()
    return hasil


def kirim_csv_survei(mesin) -> dict:
    """Sama seperti kirim_csv_petugas(), untuk jawaban survei kepuasan yang tersimpan di data_survei.csv."""
    hasil = {"ok": True, "masuk": 0, "ada": 0, "dilewati": 0, "arsip": None, "pesan": ""}
    try:
        stat = FILE_SURVEI.stat()
        mentah = pd.read_csv(FILE_SURVEI).reindex(columns=KOLOM_SURVEI)
    except FileNotFoundError:
        return hasil
    except pd.errors.EmptyDataError:
        FILE_SURVEI.unlink(missing_ok=True)
        return hasil
    except (OSError, pd.errors.ParserError) as galat:
        return dict(hasil, ok=False, pesan=f"{FILE_SURVEI.name} tidak bisa dibaca ({galat}).")
    mentah["Waktu"] = pd.to_datetime(mentah["Waktu"], errors="coerce")
    mentah["Rating"] = _ke_angka(mentah["Rating"])
    layak = mentah[mentah["Waktu"].notna() & mentah["Rating"].between(1, 5) & (mentah["Rating"] % 1 == 0)].copy()
    layak["Rating"] = layak["Rating"].astype("int64")
    hasil["dilewati"] = len(mentah) - len(layak)
    try:
        with mesin.begin() as sambung:
            if not layak.empty:
                _kunci_sinkron(sambung)
                hasil["masuk"], hasil["ada"] = _sisipkan_baru(
                    sambung, TABEL_SURVEI, layak[KOLOM_SURVEI], KOLOM_SURVEI,
                    "SELECT " + ", ".join(f'"{k}"' for k in KOLOM_SURVEI) + f' FROM {TABEL_SURVEI} WHERE "Waktu" BETWEEN :a AND :b',
                    {"a": layak["Waktu"].min().to_pydatetime(), "b": layak["Waktu"].max().to_pydatetime()})
    except Exception as galat:   # noqa: BLE001
        if _galat_koneksi(galat):
            _catat_gagal(galat)
        return dict(hasil, ok=False, masuk=0, ada=0, pesan=f"Pengiriman survei gagal, file CSV tidak diubah. {type(galat).__name__}: {_samarkan(galat)}")
    hasil["arsip"] = _arsipkan_csv(FILE_SURVEI, (stat.st_size, stat.st_mtime_ns))
    _survei_dari_db.clear()
    return hasil


def kirim_pengaturan_lokal(mesin) -> int:
    """
    pengaturan_desa.json adalah antrean lokal (ditulis saat database belum diatur atau sedang putus). Begitu database terhubung, YANG TERBARU
    MENANG: bila berkas lebih baru dari catatan di database (atau database belum punya), isinya masuk ke database; bila berkas lebih lama
    (basi), database dibiarkan. Berkas dihapus sesudahnya agar hanya ada satu sumber. Mengembalikan 1 bila isi berkas masuk ke database.
    """
    try:
        stat = FILE_PENGATURAN.stat()
        isi = json.loads(FILE_PENGATURAN.read_text(encoding="utf-8"))
        waktu_berkas = datetime.fromtimestamp(stat.st_mtime, ZONA_WIB).replace(tzinfo=None)   # kapan admin menyimpannya, bukan kapan dikirim
    except (OSError, ValueError):
        return 0
    if not isinstance(isi, dict) or not isi:
        return 0
    with mesin.begin() as sambung:
        n = sambung.execute(sql_text(
            f"INSERT INTO {TABEL_PENGATURAN} (kunci, nilai, diubah_oleh, waktu) VALUES ('konfigurasi', :nilai, 'sinkron otomatis', :waktu) "
            "ON CONFLICT (kunci) DO UPDATE SET nilai = EXCLUDED.nilai, diubah_oleh = EXCLUDED.diubah_oleh, waktu = EXCLUDED.waktu "
            f"WHERE {TABEL_PENGATURAN}.waktu IS NULL OR {TABEL_PENGATURAN}.waktu <= EXCLUDED.waktu"),   # sama detik: berkas menang, ia antrean yang tertunda
            {"nilai": json.dumps(isi, ensure_ascii=False), "waktu": waktu_berkas.strftime("%Y-%m-%d %H:%M:%S")}).rowcount
    try:
        if FILE_PENGATURAN.stat().st_mtime_ns == stat.st_mtime_ns:   # tidak ditulis ulang selama proses ini berjalan
            FILE_PENGATURAN.unlink()
    except OSError:
        pass
    _pengaturan_dari_db.clear()
    return int(n or 0)


def sinkron_csv_lokal(paksa: bool = False) -> list[str]:
    """
    Memindahkan otomatis data cadangan lokal ke database begitu database terhubung: entri petugas (data_input_petugas.csv), jawaban survei
    (data_survei.csv), dan pengaturan (pengaturan_desa.json). Tanpa tombol, tanpa data ganda. Bila gagal, dicoba lagi setelah JEDA_SINKRON
    detik (atau langsung dengan paksa=True) dan alasannya tersimpan di _status_db()["sinkron_galat"]. Mengembalikan pesan untuk notifikasi.
    """
    status = _status_db()
    if paksa:
        status["sinkron_hingga"] = 0.0
    if time.time() < status.get("sinkron_hingga", 0.0):
        return []
    ada_pengaturan = FILE_PENGATURAN.exists()
    if not (FILE_INPUT.exists() or FILE_SURVEI.exists() or ada_pengaturan):
        status["sinkron_galat"] = ""
        return []
    mesin, _ = sambungan_db()
    if mesin is None:
        return []
    pesan, galat = [], []
    if FILE_INPUT.exists():
        h = kirim_csv_petugas(mesin)
        if not h["ok"]:
            galat.append(h["pesan"])
        elif h["masuk"] or h["ada"] or h["dilewati"]:
            teks = f"{angka_id(h['masuk'])} entri petugas dari CSV lokal masuk ke database"
            pesan.append(teks + (f" ({angka_id(h['dilewati'])} baris tidak valid dilewati)" if h["dilewati"] else "") + ".")
            catat_aktivitas(f"Sinkron otomatis: {h['masuk']} entri petugas CSV lokal ke database")
    if FILE_SURVEI.exists() and mesin_fitur("survei") is not None:
        h = kirim_csv_survei(mesin)
        if not h["ok"]:
            galat.append(h["pesan"])
        elif h["masuk"]:
            pesan.append(f"{angka_id(h['masuk'])} jawaban survei dari CSV lokal masuk ke database.")
            catat_aktivitas(f"Sinkron otomatis: {h['masuk']} jawaban survei CSV lokal ke database")
    if ada_pengaturan and mesin_fitur("pengaturan") is not None:
        try:
            if kirim_pengaturan_lokal(mesin):
                pesan.append("Pengaturan (tarif, target, alamat aplikasi, tautan Google Form) dari file lokal masuk ke database.")
        except Exception as e:   # noqa: BLE001
            if _galat_koneksi(e):
                _catat_gagal(e)
            galat.append(f"Pengaturan lokal belum terkirim. {type(e).__name__}: {_samarkan(e)}")
    status["sinkron_galat"] = " ".join(galat)
    if galat:
        status["sinkron_hingga"] = time.time() + JEDA_SINKRON
    return pesan


@st.cache_resource(show_spinner=False)
def _kunci_proses() -> threading.Lock:
    """Satu kunci untuk seluruh proses server: sinkron otomatis hanya berjalan di satu sesi pada satu waktu."""
    return threading.Lock()


def sinkron_otomatis() -> None:
    """
    Dipanggil main() setiap skrip dijalankan (setelah login): memasukkan berkas bawaan proyek dan CSV lokal ke database bila ada yang
    belum masuk. Cepat bila tidak ada pekerjaan. Kegagalan tidak boleh menghentikan aplikasi; alasannya tampil di Pengaturan > Kelola Data.
    """
    kunci = _kunci_proses()
    if not kunci.acquire(blocking=False):
        return
    try:
        pesan = []
        mesin, alasan = sambungan_db()
        if mesin is not None:
            pesan += impor_otomatis_proyek()
            pesan += sinkron_csv_lokal()
        elif not alasan:   # database memang belum diatur: berkas bawaan proyek disimpan permanen ke CSV lokal
            pesan += impor_otomatis_proyek()
        if pesan:
            lama = st.session_state.get("toast")
            st.session_state["toast"] = (lama + " " if lama else "") + " ".join(pesan)
    except Exception as galat:   # noqa: BLE001
        _status_db()["sinkron_galat"] = f"{type(galat).__name__}: {_samarkan(galat)}"
    finally:
        kunci.release()


def simulasi_tersedia() -> bool:
    """Mode Simulasi Presentasi hanya ada bila FITUR_SIMULASI = true di secrets (untuk presentasi/uji coba). Bawaan: mati, agar data contoh tak tercampur."""
    try:
        nilai = st.secrets.get("FITUR_SIMULASI", False)
    except Exception:   # noqa: BLE001 - secrets.toml belum dibuat
        return False
    return str(nilai).strip().lower() in ("1", "true", "yes", "ya", "on")


def mode_data() -> str:
    """
    Sumber data yang sedang dipakai seluruh aplikasi:
    'simulasi' : tombol Mode Simulasi Presentasi aktif, memakai data contoh dan TIDAK menyentuh data asli,
    'unggahan' : pengguna mengunggah Excel/CSV di Analytics Dashboard (boleh digabung dengan entri petugas),
    'asli'     : bawaan, hanya data nyata desa dari form petugas (database Supabase, atau CSV bila database belum diatur).
    """
    if st.session_state.get("mode_simulasi"):
        return "simulasi"
    if st.session_state.get("unggahan") is not None:
        return "unggahan"
    return "asli"


def data_contoh() -> tuple[pd.DataFrame, str, str | None]:
    """Data contoh untuk Mode Simulasi: file sample_desa_wisata.xlsx, atau data sintetis bila file tidak ada atau rusak."""
    peringatan = None
    if FILE_SAMPEL.exists():
        try:
            return muat_sampel(FILE_SAMPEL.stat().st_mtime), "Simulasi: sample_desa_wisata.xlsx", None
        except Exception as galat:  # noqa: BLE001 - kegagalan dibaca pengguna, bukan crash
            peringatan = f"File contoh rusak ({galat})."
    return data_cadangan(), "Simulasi: data sintetis otomatis", peringatan


def data_dasar() -> tuple[pd.DataFrame, str, str | None]:
    """
    Data dasar menurut mode_data():
    simulasi -> data contoh (dummy) saja; unggahan -> file yang diunggah; asli -> DataFrame kosong, karena data asli
    seluruhnya berasal dari entri petugas yang ditambahkan gabung_input_petugas().
    Mengembalikan (DataFrame, keterangan sumber, peringatan atau None).
    """
    mode = mode_data()
    if mode == "simulasi":
        return data_contoh()
    peringatan = st.session_state.pop("peringatan_unggah", None)
    if mode == "unggahan":
        unggahan = st.session_state["unggahan"]
        return unggahan["df"], f"Unggahan: {unggahan['nama']} (pratinjau sesi, belum tersimpan permanen)", peringatan
    tempat = "database" if status_penyimpanan()[0] == "database" else "file CSV lokal"
    return pd.DataFrame(columns=KOLOM_WAJIB), f"Data asli desa ({tempat})", peringatan


def gabung_input_petugas(data: pd.DataFrame, sertakan: bool) -> tuple[pd.DataFrame, int]:
    """
    Menambahkan data input petugas ke `data`. Mengembalikan (DataFrame, jumlah baris tambahan).
    Mode simulasi tidak pernah digabung dengan data asli (laporan asli tidak boleh tercampur data dummy).
    Mode asli selalu berisi entri petugas saja. Mode unggahan mengikuti kotak centang `sertakan`.
    """
    mode = mode_data()
    if mode == "simulasi":
        return data, 0
    tambahan = baca_input_petugas()
    if mode == "asli":
        return tambahan, len(tambahan)
    if not sertakan or tambahan.empty:
        return data, 0
    return pd.concat([data, tambahan], ignore_index=True), len(tambahan)


def tanpa_data() -> bool:
    """True bila mode asli dan belum ada satu pun entri: halaman analitik menampilkan petunjuk, bukan grafik kosong."""
    return mode_data() == "asli" and baca_input_petugas().empty


def data_analisis() -> tuple[pd.DataFrame, str]:
    """
    Data untuk menu EDA, Rekomendasi, dan Laporan: data dasar + input petugas.
    Mengikuti pilihan kotak centang 'Sertakan data input petugas' di Analytics Dashboard
    (disimpan di session_state["pref_petugas"] agar tidak hilang saat pindah menu).
    """
    data, sumber, peringatan = data_dasar()
    if peringatan:
        st.warning(peringatan)
    gabungan, tambahan = gabung_input_petugas(data, st.session_state.get("pref_petugas", True))
    if tambahan and mode_data() == "unggahan":
        sumber += f" + {angka_id(tambahan)} entri petugas"
    elif tambahan:
        sumber += f", {angka_id(tambahan)} entri"
    return gabungan, sumber


PILIHAN_PERIODE = {"Seluruh data": None, "6 bulan terakhir": 6, "3 bulan terakhir": 3}


def pilih_periode(df: pd.DataFrame, kunci: str) -> tuple[pd.DataFrame, str]:
    """
    Pemilih periode analisis di dalam halaman (bukan di sidebar).
    Jendela waktu dihitung mundur dari tanggal data terakhir, bukan dari hari ini,
    sehingga tetap masuk akal untuk data unggahan yang lama.
    """
    pilihan = st.radio("Periode analisis", list(PILIHAN_PERIODE), horizontal=True, key=f"periode_{kunci}")
    n_bulan = PILIHAN_PERIODE[pilihan]
    if n_bulan is None:
        return df, pilihan
    batas = df["Tanggal"].max() - pd.DateOffset(months=n_bulan)
    return df[df["Tanggal"] > batas].copy(), pilihan


# ============================================================================
# 4. AUTENTIKASI
# ============================================================================
def sudah_login() -> bool:
    return bool(st.session_state.get("logged_in", False))


def hash_sandi(sandi: str, garam: bytes | None = None, iterasi: int = ITERASI_SANDI) -> str:
    """Hash kata sandi berformat 'pbkdf2_sha256$iterasi$garam$hash' (base64). buat_sandi.py menghasilkan format yang sama."""
    garam = garam if garam is not None else os.urandom(16)
    kunci = hashlib.pbkdf2_hmac("sha256", sandi.encode("utf-8"), garam, iterasi)
    return "$".join((AWALAN_HASH, str(iterasi), base64.b64encode(garam).decode("ascii"), base64.b64encode(kunci).decode("ascii")))


@functools.lru_cache(maxsize=1)
def _hash_palsu() -> str:
    """Hash pembanding untuk username yang tidak ada, supaya waktu responsnya sama dan keberadaan akun tidak bisa ditebak dari kecepatan."""
    return hash_sandi("tidak-dipakai", garam=b"\x00" * 16)


def sandi_cocok(sandi: str, akun: dict) -> bool:
    """Membandingkan kata sandi dengan hash (diutamakan) atau teks biasa milik akun, dengan perbandingan waktu-tetap."""
    tersimpan = str(akun.get("sandi_hash", "") or "").strip()
    if tersimpan:
        try:
            awalan, iterasi, garam, kunci = tersimpan.split("$")
            jumlah = int(iterasi)
            if awalan != AWALAN_HASH or not 10_000 <= jumlah <= 5_000_000:
                return False
            hitung = hashlib.pbkdf2_hmac("sha256", sandi.encode("utf-8"), base64.b64decode(garam), jumlah)
            return hmac.compare_digest(hitung, base64.b64decode(kunci))
        except (ValueError, binascii.Error):
            return False
    polos = str(akun.get("sandi", "") or "")
    return bool(polos) and hmac.compare_digest(sandi.encode("utf-8"), polos.encode("utf-8"))


def _akun_secrets() -> dict[str, dict]:
    """Akun dari st.secrets["AKUN"] (cara lama, tetap didukung): {username: {nama, peran, sandi_hash, sandi}}. Username tidak membedakan huruf besar-kecil."""
    try:
        mentah = st.secrets.get("AKUN", {})
        entri = {str(u).strip().lower(): dict(a) for u, a in mentah.items() if hasattr(a, "get")}
    except Exception:   # noqa: BLE001 - secrets.toml belum dibuat atau bagian AKUN bukan tabel
        return {}
    hasil: dict[str, dict] = {}
    for username, a in entri.items():
        sandi_hash, sandi = str(a.get("sandi_hash", "") or "").strip(), str(a.get("sandi", "") or "")
        if username and (sandi_hash or sandi):
            hasil[username] = {"nama": str(a.get("nama") or username.title()).strip(), "peran": str(a.get("peran") or PERAN_PETUGAS).strip(),
                               "sandi_hash": sandi_hash, "sandi": sandi, "aktif": True, "sumber": "Secrets"}
    return hasil


def _mode_akun() -> str:
    """'db' bila akun disimpan di database yang terhubung, 'lokal' bila DATABASE_URL tidak diatur, 'putus' bila database diatur tetapi belum terjangkau."""
    if not _url_database():
        return "lokal"
    return "db" if mesin_fitur("pengaturan") is not None else "putus"


def _urai_akun(baris, sumber: str) -> dict[str, dict]:
    """Baris (kunci, nilai JSON) menjadi {username: akun}. Baris rusak dilewati."""
    hasil: dict[str, dict] = {}
    for kunci, nilai in baris:
        try:
            a = json.loads(nilai)
            username = str(kunci)[len(AWALAN_KUNCI_AKUN):].strip().lower()
            if username and isinstance(a, dict) and a.get("sandi_hash"):
                hasil[username] = {"nama": str(a.get("nama") or username.title()), "peran": str(a.get("peran") or PERAN_PETUGAS),
                                   "sandi_hash": str(a["sandi_hash"]), "sandi": "", "aktif": bool(a.get("aktif", True)), "sumber": sumber}
        except (TypeError, ValueError):
            continue
    return hasil


@st.cache_data(ttl=15, show_spinner=False)
def _akun_dari_db(_mesin) -> dict[str, dict]:
    """Akun di tabel pengaturan_desa. Di-cache 15 detik agar halaman login tidak menanyai database pada setiap ketukan; dikosongkan saat ada perubahan."""
    with _mesin.connect() as sambung:
        baris = sambung.execute(sql_text(f"SELECT kunci, nilai FROM {TABEL_PENGATURAN} WHERE kunci LIKE :p"),
                                {"p": AWALAN_KUNCI_AKUN + "%"}).all()
    return _urai_akun(baris, "Database")


def _akun_dari_berkas() -> dict[str, dict]:
    try:
        isi = json.loads(FILE_AKUN.read_text(encoding="utf-8"))
        return _urai_akun([(AWALAN_KUNCI_AKUN + u, json.dumps(a)) for u, a in isi.items()], "Berkas lokal") if isinstance(isi, dict) else {}
    except (OSError, ValueError):
        return {}


def _akun_tersimpan() -> dict[str, dict]:
    mode = _mode_akun()
    if mode == "db":
        try:
            return _akun_dari_db(mesin_fitur("pengaturan"))
        except Exception as galat:   # noqa: BLE001 - gagal membaca: pakai akun dari Secrets saja
            _catat_gagal(galat)
            return {}
    return _akun_dari_berkas() if mode == "lokal" else {}


def semua_akun() -> dict[str, dict]:
    """Semua akun termasuk yang nonaktif. Akun di database/berkas lokal menggantikan akun bernama sama di Secrets (dipakai untuk reset sandi dan nonaktifkan)."""
    hasil = _akun_secrets()
    hasil.update(_akun_tersimpan())
    return hasil


def daftar_akun() -> dict[str, dict]:
    """Akun yang boleh login. Kosong bila belum ada akun aktif (halaman login lalu menampilkan layar setup admin pertama)."""
    return {u: a for u, a in semua_akun().items() if a.get("aktif", True)}


def simpan_akun(username: str, nama: str, peran: str, sandi_hash: str, aktif: bool, oleh: str, hanya_jika_kosong: bool = False) -> tuple[bool, str]:
    """Menyimpan (atau menimpa) satu akun di database, atau di akun_lokal.json bila DATABASE_URL tidak diatur. hanya_jika_kosong: untuk setup awal."""
    username = username.strip().lower()
    nilai = {"nama": nama, "peran": peran, "sandi_hash": sandi_hash, "aktif": bool(aktif)}
    mode = _mode_akun()
    if mode == "putus":
        return False, "Database belum terjangkau, akun belum bisa disimpan. Coba lagi sebentar lagi."
    if mode == "db":
        try:
            with mesin_fitur("pengaturan").begin() as sambung:
                if hanya_jika_kosong:
                    baris = sambung.execute(sql_text(f"SELECT kunci, nilai FROM {TABEL_PENGATURAN} WHERE kunci LIKE :p"), {"p": AWALAN_KUNCI_AKUN + "%"}).all()
                    if any(a["aktif"] for a in _urai_akun(baris, "Database").values()):
                        return False, "Sudah ada akun aktif. Muat ulang halaman lalu masuk."
                sambung.execute(sql_text(
                    f"INSERT INTO {TABEL_PENGATURAN} (kunci, nilai, diubah_oleh, waktu) VALUES (:k, :nilai, :oleh, :waktu) "
                    "ON CONFLICT (kunci) DO UPDATE SET nilai = EXCLUDED.nilai, diubah_oleh = EXCLUDED.diubah_oleh, waktu = EXCLUDED.waktu"),
                    {"k": AWALAN_KUNCI_AKUN + username, "nilai": json.dumps(nilai, ensure_ascii=False), "oleh": oleh,
                     "waktu": sekarang_wib().strftime("%Y-%m-%d %H:%M:%S")})
            _akun_dari_db.clear()
            return True, "Akun tersimpan di database."
        except Exception as galat:   # noqa: BLE001
            _catat_gagal(galat)
            return False, f"Akun gagal disimpan: {_samarkan(galat)}"
    ada = {u: {k: a[k] for k in ("nama", "peran", "sandi_hash", "aktif")} for u, a in _akun_dari_berkas().items()}
    if hanya_jika_kosong and any(a["aktif"] for a in ada.values()):
        return False, "Sudah ada akun aktif. Muat ulang halaman lalu masuk."
    ada[username] = nilai
    try:
        FILE_AKUN.write_text(json.dumps(ada, ensure_ascii=False, indent=2), encoding="utf-8")
        try:
            os.chmod(FILE_AKUN, 0o600)
        except OSError:
            pass
        return True, f"Akun tersimpan di {FILE_AKUN.name} (lokal, hanya untuk uji coba di komputer ini)."
    except OSError:
        return False, "Akun tidak bisa disimpan: server tidak mengizinkan menulis file."


def validasi_akun_baru(username: str, sandi: str, ulang: str) -> str:
    """Pesan galat bila isian akun baru tidak memenuhi aturan; string kosong bila lolos."""
    if not re.fullmatch(r"[a-z0-9_.-]{3,32}", username.strip().lower()):
        return "Username harus 3 sampai 32 karakter: huruf, angka, titik, garis bawah, atau strip (tanpa spasi)."
    if len(sandi) < MIN_SANDI:
        return f"Kata sandi terlalu pendek: minimal {MIN_SANDI} karakter. Kalimat sandi yang panjang tetapi mudah diingat lebih baik."
    if len(sandi) > 128:
        return "Kata sandi terlalu panjang (maksimal 128 karakter)."
    if sandi != ulang:
        return "Kedua isian kata sandi tidak sama."
    return ""


def _kode_setup() -> str:
    try:
        return str(st.secrets.get("KODE_SETUP", "") or "").strip()
    except Exception:   # noqa: BLE001 - secrets.toml belum dibuat
        return ""


def _akses_lokal() -> bool:
    """True bila halaman dibuka lewat localhost di komputer sendiri (bukan lewat alamat publik)."""
    try:
        host = str(st.context.headers.get("Host", "")).strip().lower()
    except Exception:   # noqa: BLE001 - st.context tidak tersedia di versi lama
        return False
    return host.split(":")[0] in ("localhost", "127.0.0.1") or host.startswith("[::1]")


def blok_setup_admin() -> None:
    """Layar pembuatan akun Admin Desa pertama, tampil di halaman login selama belum ada akun aktif."""
    mode, kode_rahasia = _mode_akun(), _kode_setup()
    st.markdown("##### Buat akun Admin Desa pertama")
    if mode == "putus":
        st.warning("DATABASE_URL sudah diatur, tetapi database belum terjangkau, jadi akun belum bisa dibuat. Periksa DATABASE_URL di Secrets, lalu muat ulang halaman.")
        return
    perlu_kode = mode == "db" or not _akses_lokal() or bool(kode_rahasia)
    if perlu_kode and len(kode_rahasia) < 8:
        st.warning("Belum ada akun. Admin: tambahkan baris KODE_SETUP = \"kode-rahasia-anda\" (minimal 8 karakter) di Secrets "
                   "(lokal: .streamlit/secrets.toml; online: App settings > Secrets), lalu muat ulang halaman. Kode ini mencegah orang lain "
                   "membuat akun admin pertama. Langkahnya ada di SERAH_TERIMA.md.")
        return
    st.caption("Belum ada akun. Isi formulir ini satu kali; akun berikutnya dibuat dari menu Pengaturan > Akun."
               + (" Kode setup ada di Secrets (KODE_SETUP)." if perlu_kode else ""))
    with st.form("form_setup_admin"):
        kode = st.text_input("Kode setup", type="password") if perlu_kode else ""
        username = st.text_input("Username admin", placeholder="mis. admin (huruf kecil, tanpa spasi)")
        nama = st.text_input("Nama tampilan", placeholder="mis. Nama Pengelola Desa")
        sandi = st.text_input("Kata sandi", type="password", placeholder=f"minimal {MIN_SANDI} karakter")
        ulang = st.text_input("Ulangi kata sandi", type="password")
        kirim = st.form_submit_button("Buat akun Admin Desa", type="primary", **lebar_penuh())
    if not kirim:
        return
    sisa = sisa_kunci_login("__setup__")
    if sisa > 0:
        st.error(f"Terlalu banyak percobaan gagal. Coba lagi dalam {sisa} detik.")
    elif perlu_kode and not hmac.compare_digest(kode.encode("utf-8"), kode_rahasia.encode("utf-8")):
        catat_gagal_login("__setup__")
        st.error("Kode setup salah.")
    elif (galat := validasi_akun_baru(username, sandi, ulang)):
        st.error(galat)
    else:
        ok, pesan = simpan_akun(username, nama.strip() or username.strip().title(), PERAN_ADMIN, hash_sandi(sandi), True, "setup awal", hanya_jika_kosong=True)
        if ok:
            st.session_state["pesan_login"] = ("info", "Akun Admin Desa sudah dibuat. Silakan masuk dengan username dan kata sandi tadi.")
            st.rerun()
        else:
            st.error(pesan)


def cek_kredensial(username: str, password: str) -> dict | None:
    """Memeriksa username dan password. Mengembalikan {nama, peran} bila cocok. Perbandingan waktu-tetap, termasuk untuk username yang tidak ada."""
    akun = daftar_akun().get(username.strip().lower())
    if akun is None:
        sandi_cocok(password, {"sandi_hash": _hash_palsu()})
        return None
    return {"nama": akun["nama"], "peran": akun["peran"]} if sandi_cocok(password, akun) else None


@st.cache_resource(show_spinner=False)
def _catatan_login() -> dict:
    """Catatan percobaan login gagal untuk seluruh server (bukan per sesi), agar membuka tab baru tidak mengulang hitungan."""
    return {"gagal": {}, "kunci": threading.Lock()}


def sisa_kunci_login(username: str) -> int:
    """Detik tersisa sampai username ini boleh mencoba lagi (0 bila tidak sedang dikunci)."""
    catatan = _catatan_login()
    with catatan["kunci"]:
        sampai = catatan["gagal"].get(username.strip().lower()[:64], {}).get("sampai", 0.0)
    return max(0, int(sampai - time.time()) + 1) if sampai > time.time() else 0


def catat_gagal_login(username: str) -> None:
    catatan, sekarang, nama = _catatan_login(), time.time(), username.strip().lower()[:64]
    with catatan["kunci"]:
        data = catatan["gagal"].setdefault(nama, {"hitung": 0, "terakhir": sekarang, "sampai": 0.0})
        if sekarang - data["terakhir"] > JENDELA_GAGAL_DETIK:
            data["hitung"] = 0
        data["hitung"] += 1
        data["terakhir"] = sekarang
        if data["hitung"] >= BATAS_GAGAL_LOGIN:
            data["sampai"], data["hitung"] = sekarang + DURASI_KUNCI_DETIK, 0
        if len(catatan["gagal"]) > 500:   # batasi memori: buang catatan yang sudah basi
            for k in [k for k, v in catatan["gagal"].items() if sekarang - v["terakhir"] > JENDELA_GAGAL_DETIK and v["sampai"] < sekarang]:
                del catatan["gagal"][k]


def reset_gagal_login(username: str) -> None:
    catatan = _catatan_login()
    with catatan["kunci"]:
        catatan["gagal"].pop(username.strip().lower()[:64], None)


def catat_aktivitas(aksi: str) -> None:
    """Mencatat aktivitas penting pada sesi ini. Riwayatnya tampil di Pengaturan > Profil & Sesi."""
    log = st.session_state.setdefault("log_aktivitas", [])
    log.append({"Waktu": sekarang_wib().strftime("%H:%M:%S"), "Aktivitas": aksi})
    del log[:-MAKS_LOG]


def periksa_idle() -> bool:
    """
    Menutup sesi bila pengguna tidak berinteraksi lebih dari DURASI_IDLE_MENIT.
    Streamlit hanya berjalan saat ada interaksi, jadi pemeriksaan dilakukan pada interaksi berikutnya.
    Mengembalikan True bila sesi baru saja ditutup.
    """
    sekarang = time.time()
    terakhir = st.session_state.get("aktif_terakhir")
    if terakhir is not None and sekarang - terakhir > DURASI_IDLE_MENIT * 60:
        st.session_state.clear()
        st.session_state["logged_in"] = False
        st.session_state["pesan_login"] = (
            "peringatan", f"Sesi berakhir karena tidak ada aktivitas selama {DURASI_IDLE_MENIT} menit. Silakan masuk kembali.")
        return True
    st.session_state["aktif_terakhir"] = sekarang
    return False


def logout() -> None:
    """Menghapus seluruh state sesi lalu kembali ke halaman login."""
    st.session_state.clear()
    st.session_state["logged_in"] = False
    st.session_state["pesan_login"] = ("info", "Anda sudah keluar dengan aman. Sampai jumpa kembali.")
    st.rerun()


def halaman_login() -> None:
    """Halaman login terpisah: kartu di tengah layar dengan logo candi."""
    st.markdown(CSS_LOGIN, unsafe_allow_html=True)
    pesan = st.session_state.pop("pesan_login", None)   # pesan sekali tampil (logout atau sesi berakhir)
    _, tengah, _ = st.columns([1, 1.15, 1])
    with tengah:
        if pesan:
            (st.info if pesan[0] == "info" else st.warning)(pesan[1])
        with st.form("form_login", clear_on_submit=False):
            st.markdown(
                html_rapat(f"""<div class="login-kepala">{LOGO_SVG}
                    <div class="judul">Kampung Majapahit Bejijong</div>
                    <p>Sistem Informasi &amp; Analytics Desa Wisata</p></div>"""),
                unsafe_allow_html=True,
            )
            username = st.text_input("Username", placeholder="Masukkan username")
            password = st.text_input("Password", type="password", placeholder="Masukkan password")
            masuk = st.form_submit_button("Masuk", type="primary", **lebar_penuh())

        if not daftar_akun():
            blok_setup_admin()
        # Proteksi terhadap tebak-tebakan password: dikunci per username untuk seluruh server, dan per sesi
        sisa_kunci = max(st.session_state.get("kunci_sampai", 0) - time.time(), 0)
        if masuk:
            sisa_kunci = max(sisa_kunci, sisa_kunci_login(username))
        if sisa_kunci > 0:
            st.error(f"Terlalu banyak percobaan gagal. Coba lagi dalam {int(sisa_kunci) + 1} detik.")
        elif masuk:
            akun = cek_kredensial(username, password)
            if akun:
                reset_gagal_login(username)
                st.session_state.update(
                    logged_in=True, username=username.strip().lower(), nama=akun["nama"], peran=akun["peran"],
                    login_waktu=sekarang_wib(), gagal=0, menu=MENU["beranda"], aktif_terakhir=time.time(),
                    toast=f"Selamat datang, {akun['nama']}.",
                )
                catat_aktivitas("Masuk ke aplikasi")
                st.rerun()   # langsung alihkan ke aplikasi utama
            else:
                catat_gagal_login(username)
                gagal = st.session_state.get("gagal", 0) + 1
                st.session_state["gagal"] = gagal
                if gagal >= BATAS_GAGAL_LOGIN:
                    st.session_state["kunci_sampai"] = time.time() + DURASI_KUNCI_DETIK
                    st.session_state["gagal"] = 0
                kunci_kini = max(st.session_state.get("kunci_sampai", 0) - time.time(), sisa_kunci_login(username))
                if kunci_kini > 0:   # percobaan terakhir yang diizinkan baru saja gagal: langsung beri tahu, bukan pada klik berikutnya
                    st.error(f"Terlalu banyak percobaan gagal. Coba lagi dalam {int(kunci_kini) + 1} detik.")
                else:
                    st.error("Username atau password salah. Periksa kembali lalu coba lagi.")

        st.markdown(
            html_rapat("""<div class="fitur-login"><span>📊 Analytics real-time</span><span>🔬 Eksplorasi data</span>
            <span>💡 Rekomendasi strategis</span><span>📝 Laporan otomatis</span></div>
            <div class="login-kaki">LP3SDM Sanggar Bhagaskara · Dikembangkan melalui program MSIB UNESA</div>"""),
            unsafe_allow_html=True,
        )


# ============================================================================
# 5. ANALITIK (fungsi hitung bersama, tidak menampilkan apa pun ke layar)
# ============================================================================
# Bagian ini murni menghitung dari DataFrame, sehingga mudah diuji dan dipakai ulang
# oleh menu EDA, Rekomendasi Strategis, dan Laporan Ringkas.

def ringkas_per(df: pd.DataFrame, kolom: str) -> pd.DataFrame:
    """
    Ringkasan per kelompok (kategori, saluran, atau kota): jumlah kunjungan, pengunjung,
    pendapatan, kepuasan rata-rata, ukuran rombongan, pendapatan per pengunjung, dan porsi
    terhadap total. Hasil diurutkan dari pengunjung terbanyak.
    """
    g = (df.groupby(kolom)
           .agg(Kunjungan=("Jumlah_Pengunjung", "size"), Pengunjung=("Jumlah_Pengunjung", "sum"),
                Pendapatan=("Total_Pendapatan", "sum"), Kepuasan=("Tingkat_Kepuasan", "mean"))
           .reset_index())
    g["Rata_per_Kunjungan"] = g["Pengunjung"] / g["Kunjungan"].clip(lower=1)
    g["Pendapatan_per_Pengunjung"] = g["Pendapatan"] / g["Pengunjung"].clip(lower=1)
    g["Porsi_Pengunjung"] = g["Pengunjung"] / max(g["Pengunjung"].sum(), 1)
    g["Porsi_Pendapatan"] = g["Pendapatan"] / max(g["Pendapatan"].sum(), 1)
    return g.sort_values("Pengunjung", ascending=False).reset_index(drop=True)


def tabel_ringkas(df: pd.DataFrame, kolom: str, judul: str) -> pd.DataFrame:
    """Versi ramah baca dari ringkas_per(): nama kolom Indonesia, porsi dalam persen. Dipakai di layar dan Excel."""
    g = ringkas_per(df, kolom)
    return pd.DataFrame({
        judul: g[kolom],
        "Jumlah Kunjungan": g["Kunjungan"],
        "Total Pengunjung": g["Pengunjung"].astype(int),
        "Total Pendapatan (Rp)": g["Pendapatan"].round(0).astype(int),
        "Rata-rata Kepuasan": g["Kepuasan"].round(2),
        "Rata-rata per Kunjungan": g["Rata_per_Kunjungan"].round(1),
        "Pendapatan per Pengunjung (Rp)": g["Pendapatan_per_Pengunjung"].round(0).astype(int),
        "Porsi Pengunjung (%)": (g["Porsi_Pengunjung"] * 100).round(1),
        "Porsi Pendapatan (%)": (g["Porsi_Pendapatan"] * 100).round(1),
    })


def ringkas_bulanan(df: pd.DataFrame) -> pd.DataFrame:
    """
    Total per bulan (bulan tanpa data diisi 0). Kolom `Lengkap` bernilai True bila data menutup
    seluruh bulan tersebut. Bulan di awal atau akhir rentang data biasanya parsial, sehingga
    tidak adil dibandingkan dengan bulan penuh saat mencari bulan puncak.
    """
    bulan = df["Tanggal"].dt.to_period("M").dt.start_time
    r = df.groupby(bulan).agg(Kunjungan=("Jumlah_Pengunjung", "size"), Pengunjung=("Jumlah_Pengunjung", "sum"),
                              Pendapatan=("Total_Pendapatan", "sum"))
    semua_bulan = pd.date_range(r.index.min(), r.index.max(), freq="MS")
    r = r.reindex(semua_bulan, fill_value=0).rename_axis("Bulan").reset_index()
    awal, akhir = df["Tanggal"].min().normalize(), df["Tanggal"].max().normalize()
    r["Lengkap"] = (r["Bulan"] >= awal) & ((r["Bulan"] + pd.offsets.MonthEnd(0)) <= akhir)
    return r


def pilih_bulan_pembanding(bulanan: pd.DataFrame) -> pd.DataFrame:
    """Bulan yang layak dibandingkan: bulan lengkap bila ada minimal dua, selain itu semua bulan."""
    return bulanan[bulanan["Lengkap"]] if int(bulanan["Lengkap"].sum()) >= 2 else bulanan


def rata_per_hari_minggu(df: pd.DataFrame) -> pd.DataFrame:
    """
    Rata-rata pengunjung per hari kalender untuk tiap hari dalam seminggu. Total dibagi jumlah
    hari tersebut dalam rentang data (bukan jumlah baris), jadi hari yang kebetulan muncul
    lebih sering dalam rentang tidak terlihat lebih ramai.
    """
    hari = pd.date_range(df["Tanggal"].min().normalize(), df["Tanggal"].max().normalize(), freq="D")
    jumlah_hari = pd.Series(hari.day_of_week).value_counts().reindex(range(7), fill_value=0)
    total = df.groupby(df["Tanggal"].dt.day_of_week)["Jumlah_Pengunjung"].sum().reindex(range(7), fill_value=0)
    rata = (total / jumlah_hari.replace(0, np.nan)).fillna(0)
    return pd.DataFrame({"Hari": NAMA_HARI, "Total": total.to_numpy(),
                         "Hari_Kalender": jumlah_hari.to_numpy(), "Rata_per_Hari": rata.to_numpy()})


def periksa_kualitas(df: pd.DataFrame, tarif: dict | None = None) -> pd.DataFrame:
    """
    Memeriksa data terhadap aturan bisnis. Mengembalikan tabel: pemeriksaan, aturan, jumlah baris bermasalah, status.
    Batas harga mengikuti rentang `tarif` resmi desa (TARIF_BAWAAN bila tidak diberikan), bukan angka yang ditanam di kode.
    """
    tarif = tarif or TARIF_BAWAAN
    harga_min, harga_maks = min(tarif.values()), max(tarif.values())
    hari_ini = hari_ini_ts()
    puas = df["Tingkat_Kepuasan"]
    jumlah, harga = df["Jumlah_Pengunjung"], df["Harga_Tiket_Per_Orang"]
    mancanegara_kat = df["Kategori_Pengunjung"] == "Wisatawan Mancanegara"
    mancanegara_kota = df["Asal_Kota"] == "Mancanegara"
    di_luar_daftar = (~df["Kategori_Pengunjung"].isin(PILIHAN_KATEGORI)
                      | ~df["Saluran_Pemasaran"].isin(PILIHAN_SALURAN)
                      | ~df["Asal_Kota"].isin(PILIHAN_KOTA))
    aturan = [
        ("Jumlah pengunjung", "2 sampai 50 orang per kunjungan", ((jumlah < 2) | (jumlah > 50)).sum()),
        ("Harga tiket", f"{rupiah(harga_min)} sampai {rupiah(harga_maks)} per orang (rentang tarif resmi)",
         ((harga < harga_min) | (harga > harga_maks)).sum()),
        ("Total pendapatan", "sama dengan jumlah pengunjung x harga tiket",
         (~np.isclose(df["Total_Pendapatan"], jumlah * harga)).sum()),
        ("Tingkat kepuasan", "1,0 sampai 5,0 (bila diisi)", ((puas < 1) | (puas > 5)).sum()),
        ("Konsistensi asal", "kategori Mancanegara hanya dari kota Mancanegara", (mancanegara_kat != mancanegara_kota).sum()),
        ("Tanggal", "tidak melewati hari ini", (df["Tanggal"] > hari_ini).sum()),
        ("Nilai kategori", "sesuai daftar baku kategori, saluran, dan kota", di_luar_daftar.sum()),
    ]
    hasil = pd.DataFrame(aturan, columns=["Pemeriksaan", "Aturan", "Baris bermasalah"])
    hasil["Baris bermasalah"] = hasil["Baris bermasalah"].astype(int)
    hasil["Status"] = np.where(hasil["Baris bermasalah"] == 0, "✅ Lolos", "⚠️ Perlu dicek")
    return hasil


def hitung_alokasi(df: pd.DataFrame, anggaran: float, bobot_pendapatan: float = 0.6) -> pd.DataFrame:
    """
    Usulan pembagian anggaran promosi ke tiap saluran pemasaran. Aturannya sengaja sederhana
    agar bisa dijelaskan kepada pengelola desa:

        skor = bobot x porsi pendapatan + (1 - bobot) x porsi pengunjung
        skor disesuaikan sedikit dengan kepuasan saluran (faktor 0,9 sampai 1,1)
        porsi anggaran = skor saluran / jumlah skor semua saluran

    Status: 'Prioritas' bila porsinya >= 1,25 x porsi rata-rata, 'Pertahankan' bila >= 0,75 x,
    selain itu 'Uji coba kecil'.
    """
    rs = ringkas_per(df, "Saluran_Pemasaran")
    n = len(rs)
    skor = bobot_pendapatan * rs["Porsi_Pendapatan"] + (1 - bobot_pendapatan) * rs["Porsi_Pengunjung"]
    rata_puas = rs["Kepuasan"].mean()
    if pd.notna(rata_puas) and rata_puas > 0:
        faktor = (rs["Kepuasan"] / rata_puas).clip(0.9, 1.1).fillna(1.0)
        skor = skor * faktor
    porsi = skor / skor.sum() if skor.sum() > 0 else pd.Series(1.0 / n, index=rs.index)
    alokasi = np.floor(porsi.to_numpy() * anggaran)
    alokasi[int(np.argmax(porsi.to_numpy()))] += anggaran - alokasi.sum()   # sisa pembulatan ke saluran teratas
    rata_porsi = 1.0 / n
    status = np.where(porsi >= 1.25 * rata_porsi, "Prioritas",
                      np.where(porsi >= 0.75 * rata_porsi, "Pertahankan", "Uji coba kecil"))
    hasil = pd.DataFrame({
        "Saluran_Pemasaran": rs["Saluran_Pemasaran"], "Pengunjung": rs["Pengunjung"].astype(int),
        "Pendapatan": rs["Pendapatan"].round(0).astype(int), "Kepuasan": rs["Kepuasan"].round(2),
        "Porsi_Usulan": porsi.to_numpy(), "Alokasi_Rp": alokasi.astype(int), "Status": status,
    })
    return hasil.sort_values("Porsi_Usulan", ascending=False).reset_index(drop=True)


URUTAN_PRIORITAS = {"Tinggi": 0, "Sedang": 1, "Info": 2}


def buat_rekomendasi(df: pd.DataFrame) -> list[dict]:
    """
    Recommendation Engine berbasis aturan. Setiap aturan membaca satu pola dari data
    (musim, hari, saluran, segmen, kepuasan, kota) lalu menghasilkan temuan dan tindakan.
    Hasilnya berupa daftar dict dengan kunci: Ikon, Judul, Prioritas, Temuan, Aksi.
    """
    hasil: list[dict] = []

    def tambah(ikon: str, judul: str, prioritas: str, temuan: str, aksi: str) -> None:
        hasil.append({"Ikon": ikon, "Judul": judul, "Prioritas": prioritas, "Temuan": temuan, "Aksi": aksi})

    # --- Aturan 1: periode puncak kunjungan ---
    kandidat = pilih_bulan_pembanding(ringkas_bulanan(df))
    if len(kandidat) >= 2:
        urut = kandidat.sort_values("Pengunjung", ascending=False)
        puncak = urut.iloc[0]
        rata_bulan = kandidat["Pengunjung"].mean()
        lebih = puncak["Pengunjung"] / rata_bulan - 1 if rata_bulan > 0 else 0.0
        tiga_teramai = ", ".join(NAMA_BULAN_PENUH[b.month - 1] for b in urut["Bulan"].head(3))
        nama_puncak = NAMA_BULAN_PENUH[puncak["Bulan"].month - 1]
        tambah("📅", "Siapkan kampanye sebelum musim puncak", "Tinggi",
               f"Bulan paling ramai: {label_bulan(puncak['Bulan'], True)} dengan {angka_id(puncak['Pengunjung'])} "
               f"pengunjung, {persen(lebih)} di atas rata-rata bulanan. Tiga bulan teramai: {tiga_teramai}.",
               f"Mulai promosi 4 sampai 6 minggu sebelum {nama_puncak}, dan pastikan pemandu, homestay, serta stok "
               f"suvenir kuningan siap menampung lonjakan kunjungan.")
    else:
        tambah("📅", "Pola musim belum bisa dibaca", "Info",
               "Data baru mencakup kurang dari dua bulan, sehingga bulan puncak belum dapat ditentukan.",
               "Lanjutkan pencatatan harian minimal 6 bulan agar periode puncak dapat diprediksi.")

    # --- Aturan 2: hari tersibuk dan tersepi (efisiensi kapasitas) ---
    if (df["Tanggal"].max() - df["Tanggal"].min()).days >= 13:
        hr = rata_per_hari_minggu(df)
        ramai, sepi = hr.loc[hr["Rata_per_Hari"].idxmax()], hr.loc[hr["Rata_per_Hari"].idxmin()]
        if ramai["Rata_per_Hari"] > sepi["Rata_per_Hari"]:
            tambah("🗓️", "Ratakan beban kunjungan dengan paket hari sepi", "Sedang",
                   f"{ramai['Hari']} paling ramai (rata-rata {ramai['Rata_per_Hari']:.1f} pengunjung per hari), "
                   f"sedangkan {sepi['Hari']} paling sepi ({sepi['Rata_per_Hari']:.1f}).",
                   f"Tawarkan paket khusus hari {sepi['Hari']} (diskon rombongan sekolah, paket edukasi, atau homestay "
                   f"hari kerja) agar pemandu dan homestay terpakai merata sepanjang minggu.")

    # --- Aturan 3 dan 4: saluran pemasaran ---
    rs = ringkas_per(df, "Saluran_Pemasaran")
    if len(rs) >= 2:
        alok = hitung_alokasi(df, 1_000_000)
        atas, bawah = alok.iloc[0], alok.iloc[-1]
        porsi = rs.set_index("Saluran_Pemasaran")
        tambah("💰", "Prioritaskan anggaran pada saluran paling produktif", "Tinggi",
               f"{atas['Saluran_Pemasaran']} menyumbang {persen(porsi.loc[atas['Saluran_Pemasaran'], 'Porsi_Pengunjung'])} "
               f"pengunjung dan {persen(porsi.loc[atas['Saluran_Pemasaran'], 'Porsi_Pendapatan'])} pendapatan. "
               f"{bawah['Saluran_Pemasaran']} paling kecil kontribusinya "
               f"({persen(porsi.loc[bawah['Saluran_Pemasaran'], 'Porsi_Pengunjung'])} pengunjung).",
               f"Alokasikan sekitar {persen(atas['Porsi_Usulan'])} anggaran promosi ke {atas['Saluran_Pemasaran']}. "
               f"Evaluasi {bawah['Saluran_Pemasaran']} lewat uji coba kecil sebelum menambah biaya. "
               f"Hitung rincinya di tab Simulasi Alokasi Anggaran.")
        teratas = rs.iloc[0]
        if teratas["Porsi_Pengunjung"] > 0.40:
            tambah("⚠️", "Kurangi ketergantungan pada satu saluran", "Tinggi",
                   f"{teratas['Saluran_Pemasaran']} menghasilkan {persen(teratas['Porsi_Pengunjung'])} dari seluruh pengunjung. "
                   f"Bila saluran ini terganggu, kunjungan bisa turun tajam.",
                   f"Kembangkan saluran lain (konten Instagram dan TikTok, kerja sama langsung dengan sekolah dan kampus) "
                   f"sambil menjaga hubungan baik dengan {teratas['Saluran_Pemasaran']}.")

    # --- Aturan 5: segmen pengunjung ---
    sg = ringkas_per(df, "Kategori_Pengunjung")
    if len(sg) >= 2:
        terbesar = sg.iloc[0]
        bernilai = sg.sort_values("Pendapatan_per_Pengunjung", ascending=False).iloc[0]
        kat_bernilai = bernilai["Kategori_Pengunjung"]
        saluran_bernilai = (df[df["Kategori_Pengunjung"] == kat_bernilai]
                            .groupby("Saluran_Pemasaran")["Jumlah_Pengunjung"].sum().idxmax())
        if terbesar["Kategori_Pengunjung"] == kat_bernilai:
            temuan = (f"{kat_bernilai} paling banyak ({persen(terbesar['Porsi_Pengunjung'])} pengunjung) sekaligus paling "
                      f"bernilai ({rupiah(bernilai['Pendapatan_per_Pengunjung'])} per pengunjung).")
            aksi = (f"Jadikan {kat_bernilai} sasaran utama: rancang paket khusus dan perkuat promosi lewat {saluran_bernilai}.")
        else:
            temuan = (f"{terbesar['Kategori_Pengunjung']} paling banyak ({persen(terbesar['Porsi_Pengunjung'])} pengunjung). "
                      f"{kat_bernilai} memberi pendapatan per pengunjung tertinggi ({rupiah(bernilai['Pendapatan_per_Pengunjung'])}) "
                      f"dan paling sering datang lewat {saluran_bernilai}.")
            aksi = (f"Rancang paket khusus {kat_bernilai} dan promosikan lewat {saluran_bernilai}, "
                    f"sambil menjaga layanan {terbesar['Kategori_Pengunjung']} sebagai basis volume.")
        tambah("🎯", "Garap segmen bernilai tinggi", "Sedang", temuan, aksi)

    # --- Aturan 6: kepuasan ---
    sg_puas = sg.dropna(subset=["Kepuasan"])
    if not sg_puas.empty:
        rendah = sg_puas.sort_values("Kepuasan").iloc[0]
        rata_puas = df["Tingkat_Kepuasan"].mean()
        prioritas = "Tinggi" if rendah["Kepuasan"] < 4.0 else "Sedang" if rendah["Kepuasan"] < 4.3 else "Info"
        temuan = f"Kepuasan rata-rata {rata_puas:.1f} dari 5."
        if len(sg_puas) >= 2:
            temuan += f" Segmen terendah: {rendah['Kategori_Pengunjung']} ({rendah['Kepuasan']:.1f})."
        aksi = ("Kumpulkan masukan langsung dari segmen ini lewat survei singkat di akhir kunjungan, lalu perbaiki "
                "titik yang paling sering dikeluhkan." if prioritas != "Info" else
                "Pertahankan kualitas layanan dan jadikan ulasan positif sebagai bahan promosi di media sosial.")
        tambah("⭐", "Jaga dan tingkatkan kepuasan", prioritas, temuan, aksi)
    else:
        tambah("⭐", "Data kepuasan belum tersedia", "Info",
               "Belum ada baris yang memiliki rating kepuasan.",
               "Minta petugas mengisi rating pada form Input Data agar kualitas layanan dapat dipantau.")

    # --- Aturan 7: asal kota domestik ---
    kt = ringkas_per(df[df["Asal_Kota"] != "Mancanegara"], "Asal_Kota")
    if len(kt) >= 2:
        besar, kecil = kt.iloc[0], kt.iloc[-1]
        tambah("🗺️", "Perluas jangkauan ke kota yang masih kecil kontribusinya", "Sedang",
               f"Kota asal domestik terbesar: {besar['Asal_Kota']} ({persen(besar['Porsi_Pengunjung'])}). "
               f"Terkecil: {kecil['Asal_Kota']} ({persen(kecil['Porsi_Pengunjung'])}).",
               f"Pertahankan pasar {besar['Asal_Kota']}. Uji kampanye digital bertarget di {kecil['Asal_Kota']} dan "
               f"kota sekitarnya, lalu bandingkan hasilnya bulan berikutnya.")

    hasil.sort(key=lambda r: URUTAN_PRIORITAS[r["Prioritas"]])   # sort stabil: urutan aturan tetap terjaga
    return hasil


def ubah_persen(baru: float, lama: float) -> float | None:
    """Perubahan relatif terhadap periode pembanding (0.12 berarti naik 12%). None bila pembanding kosong atau nol."""
    if lama is None or baru is None or pd.isna(lama) or pd.isna(baru) or float(lama) == 0:
        return None
    return float(baru) / float(lama) - 1


def buat_sorotan(df: pd.DataFrame) -> list[str]:
    """
    Tiga sampai lima temuan paling menonjol dalam kalimat siap baca. Hasilnya berupa HTML sederhana
    (tag <b>), dan teks yang berasal dari data sudah di-escape.
    """
    if df.empty or df["Jumlah_Pengunjung"].sum() <= 0:
        return []
    poin = []
    saluran = ringkas_per(df, "Saluran_Pemasaran").iloc[0]
    poin.append(f"Saluran <b>{escape(str(saluran['Saluran_Pemasaran']))}</b> paling efektif: "
                f"{persen(saluran['Porsi_Pengunjung'])} pengunjung dan {persen(saluran['Porsi_Pendapatan'])} pendapatan.")

    bulanan = pilih_bulan_pembanding(ringkas_bulanan(df))
    if len(bulanan) >= 2 and bulanan["Pengunjung"].max() > 0:
        puncak = bulanan.loc[bulanan["Pengunjung"].idxmax()]
        poin.append(f"Bulan puncak: <b>{label_bulan(puncak['Bulan'], penuh=True)}</b> dengan "
                    f"{angka_id(puncak['Pengunjung'])} pengunjung.")

    hari = rata_per_hari_minggu(df)
    ramai = hari.loc[hari["Rata_per_Hari"].idxmax()]
    if ramai["Rata_per_Hari"] > 0:
        poin.append(f"Hari paling ramai: <b>{ramai['Hari']}</b>, rata-rata {angka_id(ramai['Rata_per_Hari'])} pengunjung per hari.")

    domestik = df[df["Asal_Kota"] != "Mancanegara"]
    if domestik["Jumlah_Pengunjung"].sum() > 0:
        kota = ringkas_per(domestik, "Asal_Kota").iloc[0]
        poin.append(f"Kota asal terbanyak: <b>{escape(str(kota['Asal_Kota']))}</b> "
                    f"({persen(kota['Porsi_Pengunjung'])} dari pengunjung domestik).")

    puas = df["Tingkat_Kepuasan"].mean()
    if pd.notna(puas):
        poin.append(f"Kepuasan rata-rata pengunjung <b>{puas:.1f} dari 5</b>.")
    return poin


def tanggal_acuan(df: pd.DataFrame) -> pd.Timestamp:
    """
    Tanggal 'hari ini' untuk perbandingan bulan berjalan. Data asli memakai tanggal hari ini; mode simulasi dan data
    unggahan memakai tanggal data terakhir (data contoh/unggahan bisa saja sudah lama).
    """
    if mode_data() == "asli" or df.empty:
        return hari_ini_ts()
    return df["Tanggal"].max().normalize()


def bandingkan_bulan(df: pd.DataFrame, acuan: pd.Timestamp) -> dict:
    """
    Bulan berjalan dibandingkan dengan PERIODE YANG SAMA di bulan lalu (tanggal 1 sampai tanggal acuan), bukan dengan
    bulan penuh. Membandingkan 16 hari dengan 31 hari akan selalu tampak 'turun'. Pembanding dianggap sah (`sah`)
    hanya bila bulan lalu punya data dan data dimulai sebelum bulan itu.
    """
    awal_ini = acuan.replace(day=1)
    awal_lalu = awal_ini - pd.DateOffset(months=1)
    batas_ini = acuan + pd.Timedelta(days=1)                                   # eksklusif
    batas_lalu = min(awal_lalu + pd.Timedelta(days=acuan.day), awal_ini)       # eksklusif: sampai hari ke-N bulan lalu
    ini = df[(df["Tanggal"] >= awal_ini) & (df["Tanggal"] < batas_ini)]
    lalu = df[(df["Tanggal"] >= awal_lalu) & (df["Tanggal"] < batas_lalu)]
    awal_data = df["Tanggal"].min().normalize() if len(df) else acuan
    hari_lalu = (batas_lalu - awal_lalu).days

    def agregat(x: pd.DataFrame) -> dict:
        n, orang = len(x), int(x["Jumlah_Pengunjung"].sum())
        return {"kunjungan": n, "pengunjung": orang, "pendapatan": float(x["Total_Pendapatan"].sum()),
                "rata_rombongan": orang / n if n else None, "kepuasan": x["Tingkat_Kepuasan"].mean() if n else np.nan}
    return {
        "acuan": acuan, "awal_ini": awal_ini, "awal_lalu": awal_lalu, "hari_ke": acuan.day,
        "hari_bulan": calendar.monthrange(acuan.year, acuan.month)[1],
        "nama_ini": label_bulan(awal_ini, True), "nama_lalu": label_bulan(awal_lalu, True),
        "rentang_ini": f"1–{acuan.day} {NAMA_BULAN[acuan.month - 1]}", "rentang_lalu": f"1–{hari_lalu} {NAMA_BULAN[awal_lalu.month - 1]}",
        "ini": agregat(ini), "lalu": agregat(lalu), "sah": bool(len(lalu) > 0 and awal_data <= awal_lalu),
    }


def kepuasan_survei(acuan: pd.Timestamp, perb: dict) -> dict | None:
    """Rata-rata rating survei mandiri bulan ini dan bulan lalu (periode sama). None bila belum ada jawaban atau mode simulasi."""
    if mode_data() == "simulasi":
        return None
    survei = baca_survei()
    if survei.empty:
        return None
    ini = survei[(survei["Tanggal"] >= perb["awal_ini"]) & (survei["Tanggal"] < acuan + pd.Timedelta(days=1))]
    lalu = survei[(survei["Tanggal"] >= perb["awal_lalu"]) & (survei["Tanggal"] < perb["awal_lalu"] + pd.Timedelta(days=acuan.day))]
    return {"n_total": len(survei), "rata_total": float(survei["Rating"].mean()), "n_ini": len(ini),
            "rata_ini": float(ini["Rating"].mean()) if len(ini) else None, "n_lalu": len(lalu),
            "rata_lalu": float(lalu["Rating"].mean()) if len(lalu) else None}


def kartu_bulan_berjalan(perb: dict, survei: dict | None) -> list[dict]:
    """Empat kartu KPI bulan berjalan dengan persentase naik/turun dibanding periode sama bulan lalu."""
    ini, lalu, sah = perb["ini"], perb["lalu"], perb["sah"]
    banding = f"{perb['rentang_ini']} vs {perb['rentang_lalu']}" if sah else "belum ada pembanding bulan lalu"
    kosong = "belum ada kunjungan bulan ini"

    def d(kunci: str):
        return ubah_persen(ini[kunci], lalu[kunci]) if sah and ini["kunjungan"] else None

    if survei is not None and survei["n_ini"]:
        ket_puas = f"{survei['n_ini']} responden survei QR"
        if survei["rata_lalu"] is not None and survei["n_lalu"] >= 3 and survei["n_ini"] >= 3:
            selisih = round(survei["rata_ini"] - survei["rata_lalu"], 1)
            ket_puas += f" · {selisih:+.1f} poin vs bulan lalu" if selisih else " · stabil vs bulan lalu"
        kartu_puas = dict(ikon="⭐", label="Kepuasan Bulan Ini", nilai=f"{survei['rata_ini']:.1f} / 5.0", ket=ket_puas)
    elif survei is not None:
        kartu_puas = dict(ikon="⭐", label="Kepuasan (survei QR)", nilai=f"{survei['rata_total']:.1f} / 5.0",
                          ket=f"{survei['n_total']} responden, belum ada bulan ini")
    elif pd.notna(ini["kepuasan"]):
        kartu_puas = dict(ikon="⭐", label="Kepuasan Bulan Ini", nilai=f"{ini['kepuasan']:.1f} / 5.0", ket="rata-rata dari data kunjungan")
    else:
        kartu_puas = dict(ikon="⭐", label="Kepuasan Bulan Ini", nilai="Belum ada data", kecil=True, ket="isi lewat survei QR pengunjung")
    return [
        dict(ikon="👥", label="Pengunjung Bulan Ini", nilai=f"{angka_id(ini['pengunjung'])} Orang",
             ket=banding if ini["kunjungan"] else kosong, delta=d("pengunjung")),
        dict(ikon="💰", label="Pendapatan Bulan Ini", nilai=rupiah(ini["pendapatan"]),
             ket=(f"{banding} (Rp {angka_id(lalu['pendapatan'])})" if sah and ini["kunjungan"] else (banding if ini["kunjungan"] else kosong)),
             delta=d("pendapatan")),
        dict(ikon="🎟️", label="Rata-rata Rombongan",
             nilai=f"{ini['rata_rombongan']:.1f} Orang" if ini["rata_rombongan"] else "-",
             ket=f"dari {angka_id(ini['kunjungan'])} kunjungan", delta=d("rata_rombongan")),
        kartu_puas,
    ]


def target_aktif(df: pd.DataFrame) -> tuple[int, str]:
    """
    Target pendapatan bulanan: (nilai, jenis). 'resmi' bila admin sudah mengisinya, 'contoh' = perkiraan dari rata-rata
    bulan lengkap (hanya untuk simulasi/unggahan agar demo tidak kosong), 'belum' bila data asli dan belum diatur.
    """
    target = muat_pengaturan()["target_bulanan"]
    if target > 0 and mode_data() != "simulasi":   # simulasi memakai data contoh, jadi target resmi desa tidak ikut dipakai
        return target, "resmi"
    if mode_data() != "asli" and not df.empty:
        rata = pilih_bulan_pembanding(ringkas_bulanan(df))["Pendapatan"].mean()
        if pd.notna(rata) and rata > 0:
            return int(round(rata * 1.1 / 500_000) * 500_000) or 500_000, "contoh"
    return 0, "belum"


def tampil_target(perb: dict, target: int, jenis: str) -> None:
    """Progress bar pencapaian target pendapatan bulan berjalan, lengkap dengan proyeksi linear akhir bulan."""
    nama = perb["nama_ini"]
    if target <= 0:
        st.markdown(html_rapat(f"""<div class="target"><div class="atas"><b>🎯 Target pendapatan {escape(nama)}</b></div>
            <div class="ket">Target bulanan belum diatur. Admin Desa dapat mengisinya di <b>Pengaturan &gt; Tarif &amp; Target</b>,
            lalu progres pencapaian dan proyeksi akhir bulan muncul di sini.</div></div>"""), unsafe_allow_html=True)
        return
    nilai = perb["ini"]["pendapatan"]
    pct = nilai / target
    hari_ke, hari_bulan = perb["hari_ke"], perb["hari_bulan"]
    proyeksi = nilai / hari_ke * hari_bulan if hari_ke >= 5 and nilai > 0 else None   # laju harian rata-rata dikali jumlah hari
    isi = min(pct, 1.0) * 100
    ekstra = ""
    if proyeksi is not None and pct < 1:
        ekstra = f'<div class="proyeksi" style="left:{isi:.1f}%; width:{max(min(proyeksi / target, 1.0) * 100 - isi, 0):.1f}%"></div>'
    if pct >= 1:
        kalimat = f"Target tercapai: {rupiah(nilai)} dari target {rupiah(target)}."
    else:
        kalimat = f"{rupiah(nilai)} dari target {rupiah(target)} (sisa {rupiah(target - nilai)}, hari ke-{hari_ke} dari {hari_bulan})."
        if proyeksi is not None:
            arah = "mencapai" if proyeksi >= target else f"baru {proyeksi / target:.0%} dari"
            kalimat += (f" Bila laju harian saat ini bertahan, akhir bulan diperkirakan {rupiah(proyeksi)}, {arah} target "
                        "(estimasi linear, bukan jaminan).")
        else:
            kalimat += " Proyeksi muncul setelah hari ke-5."
    catatan = " <i>(target contoh dari rata-rata bulan lengkap; belum ditetapkan admin)</i>" if jenis == "contoh" else ""
    st.markdown(html_rapat(f"""<div class="target"><div class="atas"><b>🎯 Target pendapatan {escape(nama)}</b>
        <span class="persen">{pct:.0%}</span></div>
        <div class="jalur"><div class="isi" style="width:{isi:.1f}%"></div>{ekstra}</div>
        <div class="ket">{escape(kalimat)}{catatan}</div></div>"""), unsafe_allow_html=True)


def buat_insight(df: pd.DataFrame, perb: dict, target: tuple[int, str] | None = None, survei: dict | None = None) -> list[str]:
    """
    Kotak insight otomatis: membaca pola di data lalu menuliskannya sebagai kalimat siap baca (HTML sederhana, teks dari
    data di-escape). Setiap kalimat hanya muncul bila datanya cukup, supaya tidak menyimpulkan dari sedikit baris.
    """
    if df.empty or df["Jumlah_Pengunjung"].sum() <= 0:
        return []
    poin: list[str] = []
    rentang_hari = (df["Tanggal"].max().normalize() - df["Tanggal"].min().normalize()).days + 1
    if rentang_hari >= 14:
        hari = rata_per_hari_minggu(df)
        ramai = hari.loc[hari["Rata_per_Hari"].idxmax()]
        if ramai["Rata_per_Hari"] > 0:
            poin.append(f"Hari kunjungan terpadat adalah <b>{ramai['Hari']}</b>, rata-rata {angka_id(ramai['Rata_per_Hari'])} pengunjung per hari.")

    awal_bulan = df["Tanggal"].max().normalize().replace(day=1)
    bulan_ini = df[df["Tanggal"] >= awal_bulan]
    for sumber_df, frasa in ((bulan_ini, "bulan ini"), (df, "pada periode ini")):
        g = sumber_df.groupby("Saluran_Pemasaran")["Jumlah_Pengunjung"].agg(n="size", rata="mean")
        g = g[g["n"] >= 3]
        if not g.empty:
            atas = g["rata"].idxmax()
            poin.append(f"Saluran <b>{escape(str(atas))}</b> membawa rombongan terbesar {frasa}: rata-rata "
                        f"{g.loc[atas, 'rata']:.1f} orang per kunjungan (dari {angka_id(g.loc[atas, 'n'])} kunjungan).")
            break

    ini, lalu = perb["ini"], perb["lalu"]
    if perb["sah"] and ini["kunjungan"] and lalu["pendapatan"] > 0:
        ubah = ubah_persen(ini["pendapatan"], lalu["pendapatan"])
        arah = "naik" if ubah >= 0 else "turun"
        poin.append(f"Pendapatan {perb['rentang_ini']} mencapai <b>{rupiah(ini['pendapatan'])}</b>, {arah} "
                    f"<b>{abs(ubah):.0%}</b> dibanding periode sama bulan lalu ({perb['rentang_lalu']}).")

    domestik = df[df["Asal_Kota"] != "Mancanegara"]
    if domestik["Jumlah_Pengunjung"].sum() > 0:
        kota = ringkas_per(domestik, "Asal_Kota")
        teratas = kota.iloc[0]
        kalimat = (f"Kota asal terbanyak adalah <b>{escape(str(teratas['Asal_Kota']))}</b> "
                   f"({persen(teratas['Porsi_Pengunjung'])} pengunjung domestik)")
        besar = kota[kota["Kunjungan"] >= 3].sort_values("Rata_per_Kunjungan", ascending=False)
        if not besar.empty and besar.iloc[0]["Asal_Kota"] != teratas["Asal_Kota"]:
            kalimat += (f", sedangkan rombongan dari <b>{escape(str(besar.iloc[0]['Asal_Kota']))}</b> paling besar "
                        f"(rata-rata {besar.iloc[0]['Rata_per_Kunjungan']:.1f} orang). Keduanya kandidat utama target promosi.")
        else:
            kalimat += ". Kota ini kandidat utama target promosi."
        poin.append(kalimat)

    if target and target[0] > 0 and ini["kunjungan"]:
        pct = ini["pendapatan"] / target[0]
        poin.append(f"Pendapatan bulan ini baru <b>{pct:.0%}</b> dari target {rupiah(target[0])}." if pct < 1
                    else f"Target pendapatan bulan ini <b>sudah tercapai</b> ({pct:.0%}).")
    if survei is not None and survei["n_total"] >= 3:
        poin.append(f"Survei mandiri pengunjung memberi rating rata-rata <b>{survei['rata_total']:.1f} dari 5</b> "
                    f"({angka_id(survei['n_total'])} responden).")
    return poin[:6]


def buat_narasi(df: pd.DataFrame, periode: str) -> list[dict]:
    """
    Ringkasan eksekutif otomatis (data storytelling): tiap bagian berupa dict {Judul, Teks}.
    Kalimat dirangkai dari angka-angka di data, sehingga laporan selalu ikut berubah
    bila periode atau data berubah.
    """
    bagian: list[dict] = []
    total_p = int(df["Jumlah_Pengunjung"].sum())
    total_r = float(df["Total_Pendapatan"].sum())
    n = len(df)
    rata_puas = df["Tingkat_Kepuasan"].mean()
    teks = (f"Pada periode {periode.lower()} ({tgl_id(df['Tanggal'].min())} sampai {tgl_id(df['Tanggal'].max())}), "
            f"Kampung Majapahit Bejijong mencatat {angka_id(total_p)} pengunjung dari {angka_id(n)} kunjungan, "
            f"dengan pendapatan tiket {rupiah(total_r)}. Satu kunjungan rata-rata membawa {total_p / max(n, 1):.1f} orang, "
            f"dan setiap pengunjung menyumbang {rupiah(total_r / max(total_p, 1))}.")
    if pd.notna(rata_puas):
        teks += f" Tingkat kepuasan rata-rata {rata_puas:.1f} dari 5."
    bagian.append({"Judul": "Gambaran umum", "Teks": teks})

    bulanan = ringkas_bulanan(df)
    kandidat = pilih_bulan_pembanding(bulanan)
    if len(kandidat) >= 2:
        puncak = kandidat.loc[kandidat["Pengunjung"].idxmax()]
        sepi = kandidat.loc[kandidat["Pengunjung"].idxmin()]
        teks = (f"Bulan teramai adalah {label_bulan(puncak['Bulan'], True)} ({angka_id(puncak['Pengunjung'])} pengunjung), "
                f"sedangkan bulan tersepi adalah {label_bulan(sepi['Bulan'], True)} ({angka_id(sepi['Pengunjung'])}).")
        lengkap = bulanan[bulanan["Lengkap"]]
        if len(lengkap) >= 2:
            terakhir, sebelumnya = lengkap.iloc[-1], lengkap.iloc[-2]
            if sebelumnya["Pengunjung"] > 0:
                selisih = terakhir["Pengunjung"] / sebelumnya["Pengunjung"] - 1
                arah = "naik" if selisih >= 0 else "turun"
                teks += (f" Dibanding {label_bulan(sebelumnya['Bulan'], True)}, kunjungan {label_bulan(terakhir['Bulan'], True)} "
                         f"{arah} {persen(abs(selisih))}.")
    else:
        teks = "Data belum mencakup cukup bulan untuk membandingkan tren dari bulan ke bulan."
    bagian.append({"Judul": "Tren kunjungan", "Teks": teks})

    sg = ringkas_per(df, "Kategori_Pengunjung")
    terbesar = sg.iloc[0]
    teks = (f"Segmen terbesar adalah {terbesar['Kategori_Pengunjung']} dengan {persen(terbesar['Porsi_Pengunjung'])} "
            f"pengunjung dan {persen(terbesar['Porsi_Pendapatan'])} pendapatan.")
    if len(sg) >= 2:
        bernilai = sg.sort_values("Pendapatan_per_Pengunjung", ascending=False).iloc[0]
        if bernilai["Kategori_Pengunjung"] != terbesar["Kategori_Pengunjung"]:
            teks += (f" Pendapatan per pengunjung tertinggi justru dari {bernilai['Kategori_Pengunjung']} "
                     f"({rupiah(bernilai['Pendapatan_per_Pengunjung'])}).")
    bagian.append({"Judul": "Segmen pengunjung", "Teks": teks})

    rs = ringkas_per(df, "Saluran_Pemasaran")
    teratas = rs.iloc[0]
    teks = (f"{teratas['Saluran_Pemasaran']} adalah saluran paling efektif: {persen(teratas['Porsi_Pengunjung'])} "
            f"pengunjung dan {persen(teratas['Porsi_Pendapatan'])} pendapatan.")
    if len(rs) >= 2:
        terkecil = rs.iloc[-1]
        teks += (f" Saluran dengan kontribusi terkecil adalah {terkecil['Saluran_Pemasaran']} "
                 f"({persen(terkecil['Porsi_Pengunjung'])} pengunjung).")
    bagian.append({"Judul": "Efektivitas pemasaran", "Teks": teks})

    sg_puas = sg.dropna(subset=["Kepuasan"])
    if not sg_puas.empty and pd.notna(rata_puas):
        tinggi = sg_puas.sort_values("Kepuasan", ascending=False).iloc[0]
        teks = f"Kepuasan rata-rata {rata_puas:.1f} dari 5."
        if len(sg_puas) >= 2:
            rendah = sg_puas.sort_values("Kepuasan").iloc[0]
            teks += (f" Segmen paling puas: {tinggi['Kategori_Pengunjung']} ({tinggi['Kepuasan']:.1f}). "
                     f"Segmen yang perlu diperhatikan: {rendah['Kategori_Pengunjung']} ({rendah['Kepuasan']:.1f}).")
        bagian.append({"Judul": "Kepuasan pengunjung", "Teks": teks})

    rekom = buat_rekomendasi(df)[:3]
    daftar = "\n".join(f"{i}. {r['Judul']}: {r['Aksi']}" for i, r in enumerate(rekom, start=1))   # satu baris per langkah
    bagian.append({"Judul": "Langkah yang disarankan", "Teks": daftar})
    return bagian


# ============================================================================
# 6. KOMPONEN & HALAMAN
# ============================================================================
def banner(label: str, judul: str, deskripsi: str) -> None:
    """Banner header bernuansa terakota dan emas di bagian atas setiap halaman, lengkap dengan tanggal hari ini."""
    st.markdown(
        html_rapat(f"""<div class="banner"><div class="atas"><small>{escape(label)}</small>
        <span class="tgl">📅 {tgl_id(sekarang_wib())}</span></div>
        <h1>{escape(judul)}</h1><p>{escape(deskripsi)}</p></div><div class="bata"></div>"""),
        unsafe_allow_html=True,
    )


def sidebar_navigasi() -> str:
    """Sidebar setelah login: merek, kartu akun aktif, dan menu navigasi (st.sidebar.radio)."""
    nama, peran, username = (escape(str(st.session_state[k])) for k in ("nama", "peran", "username"))
    with st.sidebar:
        st.markdown(
            html_rapat(f"""<div class="merek">{logo_svg(48)}
            <div><b>Kampung Majapahit</b><span>Bejijong, Trowulan, Mojokerto</span></div></div>"""),
            unsafe_allow_html=True,
        )
        st.markdown(
            html_rapat(f"""<div class="akun"><div class="avatar">{escape(inisial(st.session_state['nama']))}</div>
            <div><b>{nama}</b><span>{peran} · @{username}</span></div></div>"""),
            unsafe_allow_html=True,
        )
        st.markdown('<div class="judul-menu">MENU UTAMA</div>', unsafe_allow_html=True)
        pilihan = st.radio("Menu", list(MENU.values()), key="menu", label_visibility="collapsed")
        st.markdown("---")
        if simulasi_tersedia():
            st.toggle("🎭 Mode Simulasi Presentasi", key="mode_simulasi",
                      help="Menampilkan data contoh untuk demo. Data asli desa tidak ikut dihitung, jadi laporan asli tidak tercampur data dummy.")
            st.caption("Data contoh aktif, data asli disembunyikan." if st.session_state.get("mode_simulasi")
                       else "Menampilkan data asli desa.")
    return pilihan


# ---------- Menu 1: Beranda ----------
def halaman_beranda() -> None:
    banner("Selamat datang", f"Halo, {st.session_state['nama']}",
           "Sistem informasi dan dashboard analitik untuk memantau kunjungan, pemasaran, dan pendapatan "
           "Desa Wisata Kampung Majapahit Bejijong.")

    # Ringkasan cepat dari data yang tersedia (data dasar + input petugas)
    df, sumber, _ = data_dasar()
    gabungan, _ = gabung_input_petugas(df, True)   # lewat fungsi ini agar tipe tanggal tetap benar saat input petugas kosong
    total_p, total_r = int(gabungan["Jumlah_Pengunjung"].sum()), float(gabungan["Total_Pendapatan"].sum())
    acuan = tanggal_acuan(gabungan)
    perb = bandingkan_bulan(gabungan, acuan)
    survei = kepuasan_survei(acuan, perb)
    baris_kpi(kartu_bulan_berjalan(perb, survei))
    st.caption(f"Persentase membandingkan tanggal {perb['rentang_ini']} dengan tanggal {perb['rentang_lalu']} (periode yang sama bulan lalu). "
               f"Sejak {tgl_id(gabungan['Tanggal'].min())}: {angka_id(total_p)} pengunjung, {rupiah(total_r)}. Sumber: {sumber}.")
    target = target_aktif(gabungan)
    tampil_target(perb, *target)
    tampil_sorotan(buat_insight(gabungan, perb, target, survei), judul="💡 Insight otomatis dari data")
    kiri, kanan = st.columns([3, 2])
    with kiri:
        semua = ringkas_bulanan(gabungan)
        warna = [TERAKOTA if lengkap else "#DDBFB4" for lengkap in semua["Lengkap"]]
        fig = go.Figure(go.Bar(x=[label_bulan(b) for b in semua["Bulan"]], y=semua["Pengunjung"], marker_color=warna,
                               hovertemplate="%{x}<br>%{y:,.0f} orang<extra></extra>"))
        fig.update_layout(title="Pengunjung per bulan", bargap=0.25, showlegend=False, height=330)
        tampil_grafik(fig)
        st.caption("Batang pucat adalah bulan yang datanya belum lengkap.")
    with kanan:
        st.markdown("##### Saran prioritas teratas")
        rekom = buat_rekomendasi(gabungan)
        if rekom:
            st.markdown(kartu_rekomendasi(rekom[0]), unsafe_allow_html=True)
        st.button("Lihat semua rekomendasi →", key="beranda_ke_rekomendasi", on_click=pindah_menu,
                  args=(MENU["rekomendasi"],))

    st.write("")
    kiri, kanan = st.columns(2)
    with kiri:
        st.markdown(html_rapat(
            """<div class="kartu"><h4>Tentang proyek</h4>
            <p>Aplikasi ini adalah luaran proyek akhir Studi Independen Bersertifikat (MSIB) mahasiswa D4 Manajemen
            Informatika, Universitas Negeri Surabaya, bersama PT Mitra Talenta Group (Celerates). Tujuannya
            mengubah data operasional desa wisata menjadi informasi yang mudah dibaca: tren kunjungan, asal wisatawan,
            efektivitas saluran promosi, dan pendapatan tiket. Hasilnya membantu pengelola menyusun strategi promosi
            berbasis data.</p></div>"""), unsafe_allow_html=True)
    with kanan:
        st.markdown(html_rapat(
            """<div class="kartu"><h4>Mitra desa wisata</h4>
            <p><b>LP3SDM Sanggar Bhagaskara</b><br>Kampung Majapahit Bejijong<br>
            Jl. Kebudayaan 3, Bejijong, Trowulan, Mojokerto 61362.</p>
            <p>Desa wisata warisan Majapahit dengan homestay berarsitektur bata merah, kerajinan patung kuningan,
            dan atraksi seni budaya. Pengelola membutuhkan pengolahan data dan optimalisasi promosi, dan aplikasi ini
            dirancang untuk kebutuhan tersebut.</p></div>"""), unsafe_allow_html=True)

    st.write("")
    st.subheader("Panduan penggunaan")
    langkah = [
        ("Pantau di Analytics Dashboard", "Lihat KPI, tren, dan efektivitas saluran. Unggah Excel atau CSV di panel Sumber Data & Filter bila punya data sendiri."),
        ("Pahami data lewat EDA", "Cek kualitas data, sebaran, pola waktu, dan segmen pengunjung sebelum mengambil keputusan."),
        ("Ambil keputusan", "Rekomendasi Strategis memberi saran dan simulasi anggaran. Laporan Ringkas merangkumnya untuk diunduh."),
        ("Catat kunjungan harian", "Petugas mengisi form di menu Input Data. Total pendapatan dihitung otomatis dan langsung masuk analisis."),
    ]
    kolom = st.columns(4)
    for i, (judul, isi) in enumerate(langkah):
        kolom[i].markdown(
            html_rapat(f"""<div class="kartu" style="min-height:240px"><div class="langkah"><b class="no">{i + 1}</b>
            <div><b>{judul}</b><p style="margin:4px 0 0 0">{isi}</p></div></div></div>"""),
            unsafe_allow_html=True,
        )


# ---------- Menu 2: Analytics Dashboard (panel Sumber Data & Filter di atas halaman) ----------
def _selesai_simpan_unggahan(nama: str, hasil: dict, catatan: list[str]) -> None:
    """Langkah setelah berkas berhasil tersimpan ke database: tampil sebagai data asli, uploader dikosongkan, notifikasi dikirim."""
    st.session_state.pop("unggahan", None)   # data kini ada di database dan tampil sebagai data asli desa
    st.session_state.pop("tanda_berkas", None)
    st.session_state["versi_uploader"] = st.session_state.get("versi_uploader", 0) + 1
    st.session_state["toast"] = pesan_impor(nama, hasil)
    semua_catatan = catatan + hasil["catatan"]
    if semua_catatan:
        st.session_state["peringatan_unggah"] = f"Catatan untuk {nama}: " + "; ".join(semua_catatan) + "."
    catat_aktivitas(f"Mengunggah dan menyimpan ke {'CSV lokal' if hasil.get('tempat') == 'lokal' else 'database'}: {nama} (+{hasil['baru']} baris)")


def _proses_unggahan(nama: str, isi: bytes, simpan: bool) -> None:
    """Membaca berkas baru. Bila `simpan`, langsung disimpan permanen (database, atau CSV lokal tanpa database); bila gagal atau tidak diminta, dipakai sebagai pratinjau sesi ini."""
    try:
        df, catatan = baca_data_bersih(nama, isi)
    except Exception as galat:  # noqa: BLE001 - alasannya dibaca pengguna, bukan crash
        st.session_state.pop("unggahan", None)
        st.session_state["peringatan_unggah"] = f"Berkas '{nama}' tidak bisa dipakai ({str(galat).rstrip('.')}). Tidak ada data yang disimpan."
        return
    if simpan:
        hasil = simpan_impor(nama, df, st.session_state.get("username", "-"))
        if hasil["ok"]:
            _selesai_simpan_unggahan(nama, hasil, catatan)
            return
        st.session_state["peringatan_unggah"] = (f"Berkas '{nama}' BELUM tersimpan permanen. {hasil['pesan']} "
                                                  "Datanya ditampilkan sebagai pratinjau; tekan tombol Simpan unggahan ini setelah masalahnya teratasi.")
    else:
        st.session_state["peringatan_unggah"] = (f"{nama} hanya menjadi pratinjau selama sesi ini dan TIDAK tersimpan permanen (kotak simpan tidak dicentang). "
                                                  + ("Catatan: " + "; ".join(catatan) + "." if catatan else "")).strip()
        st.session_state["toast"] = f"{nama} dimuat sebagai pratinjau (belum disimpan permanen)."
    st.session_state["unggahan"] = {"nama": nama, "df": df}
    catat_aktivitas(f"Memuat pratinjau data: {nama}")


def _unggah_berkas() -> None:
    """
    Pengunggah data kunjungan di panel atas Dashboard. Excel (semua lembar), CSV, TSV, TXT, dan JSON diterima. Berkas LANGSUNG tersimpan
    permanen dan tampil di dashboard sebagai data asli desa: di database bila terhubung, atau di file CSV lokal bila belum (nanti dikirim
    otomatis ke database). Mengunggah berkas yang sama lagi tidak menggandakan data. Bila kotak simpan dimatikan, berkas hanya menjadi
    pratinjau selama sesi ini.
    Dipisah dari filter agar tetap tampil saat data asli masih kosong.
    """
    if st.session_state.get("mode_simulasi"):
        st.info("Mode Simulasi aktif: unggahan file dinonaktifkan. Matikan sakelar simulasi di sidebar untuk memakai data asli.")
        return
    mesin, alasan = sambungan_db()
    terhubung = mesin is not None
    versi = st.session_state.get("versi_uploader", 0)   # naikkan versi untuk mengosongkan widget uploader
    berkas = st.file_uploader("Unggah data kunjungan (Excel, CSV, atau lainnya)", type=[e.lstrip(".") for e in EKSTENSI_DATA],
                              key=f"uploader_{versi}",
                              help="Kolom wajib: " + ", ".join(LABEL_KOLOM[c] for c in KOLOM_WAJIB)
                              + ". Header dengan atau tanpa garis bawah sama-sama diterima. Excel dengan beberapa lembar dibaca semuanya.")
    if terhubung:
        simpan = st.checkbox("Simpan permanen ke database", value=True, key="simpan_unggahan",
                             help="Bila dicentang, data yang diunggah langsung tersimpan di database dan tetap ada setelah aplikasi restart. "
                                  "Mengunggah berkas yang sama lagi tidak menggandakan data.")
    else:
        simpan = st.checkbox("Simpan permanen di komputer ini (file CSV lokal)", value=True, key="simpan_unggahan",
                             help=f"Database belum terhubung, jadi data disimpan di {FILE_INPUT.name} di samping app.py dan tetap ada setelah refresh atau restart. "
                                  "Begitu DATABASE_URL diisi, isinya dikirim otomatis ke database tanpa data ganda. Mengunggah berkas yang sama lagi tidak menggandakan data.")
        st.caption("ℹ️ Database belum terhubung" + (f" ({alasan})" if alasan else "") + f". Unggahan disimpan di {FILE_INPUT.name} dan otomatis dikirim ke database "
                   "setelah DATABASE_URL diisi. Di hosting gratis file lokal bisa hilang saat server restart, jadi isi DATABASE_URL untuk penyimpanan yang benar-benar permanen.")
    if berkas is not None:
        tanda_berkas = (berkas.name, berkas.size)
        if st.session_state.get("tanda_berkas") != tanda_berkas:   # proses hanya saat file baru
            st.session_state["tanda_berkas"] = tanda_berkas
            _proses_unggahan(berkas.name, berkas.getvalue(), simpan)
            st.rerun()
    if "unggahan" in st.session_state:
        aktif = st.session_state["unggahan"]
        if st.button("💾 Simpan unggahan ini secara permanen", key="simpan_unggahan_aktif", type="primary", **lebar_penuh()):
            hasil = simpan_impor(aktif["nama"], aktif["df"], st.session_state.get("username", "-"))
            if hasil["ok"]:
                _selesai_simpan_unggahan(aktif["nama"], hasil, [])
                st.rerun()
            else:
                st.error(hasil["pesan"])
        if st.button("Hapus unggahan, kembali ke data asli", **lebar_penuh()):
            st.session_state.pop("unggahan", None)
            st.session_state.pop("tanda_berkas", None)
            st.session_state["versi_uploader"] = versi + 1
            st.rerun()


def panel_sumber_filter():
    """
    Panel 'Sumber Data & Filter Dashboard' di bagian atas Analytics Dashboard (pengganti unggah dan filter yang dulu di sidebar).
    Isinya dalam grid sejajar: pengunggah Excel/CSV, sumber aktif, kotak centang input petugas (mode unggahan), rentang tanggal,
    serta filter kategori, saluran, dan asal kota. Panel tertutup secara bawaan agar halaman tetap lega (terbuka otomatis
    bila belum ada data), dan ringkasan filter tetap terlihat di bawahnya.
    Mengembalikan (data terfilter, data periode pembanding atau None, keterangan pembanding, data semua tanggal),
    atau None bila belum ada data asli (pemanggil lalu menampilkan petunjuk data kosong).
    Elemen terakhir hanya terkena filter kategori/saluran/kota; dipakai KPI bulan berjalan yang tidak mengikuti rentang tanggal.
    Periode pembanding adalah rentang sama panjang tepat sebelum rentang terpilih, dengan filter lain yang sama.
    Hanya tersedia bila rentang pembanding itu seluruhnya berada di dalam data.
    """
    kosong = tanpa_data()
    keluaran = None
    ringkasan = ""
    with st.expander("📊 Sumber Data & Filter Dashboard", expanded=kosong):
        kiri, kanan = st.columns([1.6, 1], gap="large")
        with kiri:
            _unggah_berkas()   # lebih dulu, sebab unggahan baru memicu st.rerun()
        data, sumber, peringatan = data_dasar()
        sertakan = True
        with kanan:
            st.markdown("**Sumber aktif**")
            st.caption(sumber)
            if mode_data() == "unggahan":   # hanya mode unggahan yang punya pilihan menggabung dengan entri petugas
                sertakan = st.checkbox("Sertakan data input petugas", value=st.session_state.get("pref_petugas", True),
                                       help="Gabungkan data dari form Input Data Pengunjung ke dashboard dan menu analisis lain.")
                st.session_state["pref_petugas"] = sertakan   # dibaca data_analisis() agar pilihan ini ikut ke menu lain
        if kosong:
            st.caption("Belum ada data kunjungan asli. Unggah file di atas, atau catat kunjungan lewat menu Input Data Pengunjung.")
        else:
            df, tambahan = gabung_input_petugas(data, sertakan)
            if tambahan and mode_data() == "unggahan":
                kanan.caption(f"+ {angka_id(tambahan)} entri dari petugas")
            st.markdown('<div class="judul-filter">FILTER DATA</div>', unsafe_allow_html=True)
            tanda = f"{sumber}-{len(df)}"   # key widget ikut berubah saat data berubah, sehingga filter kembali ke bawaan
            tgl_min, tgl_maks = df["Tanggal"].min().date(), df["Tanggal"].max().date()
            k_tgl, k_kat, k_sal, k_kota = st.columns([1.3, 1, 1, 1], gap="medium")
            rentang = k_tgl.date_input("Rentang tanggal", value=(tgl_min, tgl_maks), min_value=tgl_min, max_value=tgl_maks,
                                       key=f"tgl_{tanda}")
            if isinstance(rentang, (tuple, list)):
                mulai, selesai = (rentang[0], rentang[-1]) if len(rentang) else (tgl_min, tgl_maks)
            else:
                mulai = selesai = rentang

            def multi(kolom_layar, label: str, kolom: str, kunci: str) -> tuple[list[str], int]:
                pilihan = sorted(df[kolom].dropna().unique().tolist())
                terpilih = kolom_layar.multiselect(label, pilihan, default=pilihan, key=f"{kunci}_{tanda}")
                return terpilih, len(pilihan)

            kat, n_kat = multi(k_kat, "Kategori pengunjung", "Kategori_Pengunjung", "kat")
            sal, n_sal = multi(k_sal, "Saluran pemasaran", "Saluran_Pemasaran", "sal")
            kota, n_kota = multi(k_kota, "Asal kota", "Asal_Kota", "kota")

            # Semua filter diterapkan sekaligus. Tiap perubahan widget menjalankan ulang skrip,
            # sehingga KPI dan grafik diperbarui secara real-time.
            def terapkan(awal: date, akhir: date) -> pd.DataFrame:
                mask = ((df["Tanggal"].dt.date >= awal) & (df["Tanggal"].dt.date <= akhir) & df["Kategori_Pengunjung"].isin(kat)
                        & df["Saluran_Pemasaran"].isin(sal) & df["Asal_Kota"].isin(kota))
                return df.loc[mask].copy()

            hasil = terapkan(mulai, selesai)
            semua_tanggal = terapkan(tgl_min, tgl_maks)
            dipersempit = len(kat) < n_kat or len(sal) < n_sal or len(kota) < n_kota
            ringkasan = (f"📌 {sumber} · {angka_id(len(hasil))} dari {angka_id(len(df))} baris tampil · "
                         f"{tgl_id(pd.Timestamp(mulai))} sampai {tgl_id(pd.Timestamp(selesai))}"
                         + (" · filter kategori/saluran/kota aktif" if dipersempit else ""))
            panjang = (selesai - mulai).days + 1
            awal_banding, akhir_banding = mulai - timedelta(days=panjang), mulai - timedelta(days=1)
            if awal_banding < tgl_min:
                keluaran = (hasil, None, ("Perbandingan dengan periode sebelumnya muncul saat rentang tanggal dipersingkat, "
                                          "misalnya hanya 3 bulan terakhir."), semua_tanggal)
            else:
                banding = terapkan(awal_banding, akhir_banding)
                if banding.empty:
                    keluaran = (hasil, None, "Tidak ada data pada periode sebelumnya untuk kombinasi filter ini.", semua_tanggal)
                else:
                    keluaran = (hasil, banding, (f"Persentase pada kartu membandingkan dengan {panjang} hari sebelumnya "
                                                 f"({tgl_id(pd.Timestamp(awal_banding))} sampai {tgl_id(pd.Timestamp(akhir_banding))}), "
                                                 "filter sama."), semua_tanggal)
    if peringatan:   # di luar panel supaya tetap terbaca walau panel tertutup
        st.warning(peringatan)
    if ringkasan:
        st.caption(ringkasan)
    return keluaran


def halaman_dashboard() -> None:
    banner("Analytics Dashboard", "Dashboard Analytics Desa Wisata",
           "Pantau kunjungan, efektivitas pemasaran, dan pendapatan tiket secara real-time.")
    hasil_panel = panel_sumber_filter()
    if hasil_panel is None:
        halaman_data_kosong()
        return
    df, banding, ket_banding, semua_tanggal = hasil_panel

    if df.empty:
        st.warning("Tidak ada data untuk kombinasi filter ini. Ubah rentang tanggal atau pilihan filter pada panel "
                   "Sumber Data & Filter Dashboard di atas.")
        return

    # ---- Bagian atas: insight otomatis, KPI bulan berjalan, dan progres target ----
    acuan = tanggal_acuan(semua_tanggal)
    perb = bandingkan_bulan(semua_tanggal, acuan)
    survei = kepuasan_survei(acuan, perb)
    target = target_aktif(semua_tanggal)
    tampil_sorotan(buat_insight(df, perb, target, survei), judul="💡 Insight otomatis dari data")
    st.markdown("##### Bulan berjalan")
    baris_kpi(kartu_bulan_berjalan(perb, survei))
    st.caption(f"Persentase membandingkan tanggal {perb['rentang_ini']} dengan tanggal {perb['rentang_lalu']} (periode yang sama bulan lalu). "
               "Mengikuti filter kategori, saluran, dan kota, tetapi tidak terpengaruh rentang tanggal.")
    tampil_target(perb, *target)
    st.markdown("##### Seluruh rentang tanggal terpilih")

    total_pengunjung = int(df["Jumlah_Pengunjung"].sum())
    total_pendapatan = float(df["Total_Pendapatan"].sum())
    per_saluran = df.groupby("Saluran_Pemasaran")["Jumlah_Pengunjung"].sum().sort_values(ascending=False)
    saluran_top, pengunjung_top = per_saluran.index[0], int(per_saluran.iloc[0])
    rata_puas = df["Tingkat_Kepuasan"].mean()   # entri petugas tanpa rating diabaikan otomatis (NaN)
    d_pengunjung = d_pendapatan = None
    ket_puas = "skala penilaian 1 sampai 5" if pd.notna(rata_puas) else "petugas tidak menilai; lihat tab Survei Kepuasan"
    if banding is not None:
        d_pengunjung = ubah_persen(total_pengunjung, banding["Jumlah_Pengunjung"].sum())
        d_pendapatan = ubah_persen(total_pendapatan, banding["Total_Pendapatan"].sum())
        puas_lama = banding["Tingkat_Kepuasan"].mean()
        if pd.notna(rata_puas) and pd.notna(puas_lama):
            selisih = round(rata_puas - puas_lama, 1)
            ket_puas = f"{selisih:+.1f} poin dari periode sebelumnya" if selisih else "stabil dari periode sebelumnya"
    baris_kpi([
        dict(ikon="👥", label="Total Pengunjung", nilai=f"{angka_id(total_pengunjung)} Orang",
             ket=f"dari {angka_id(len(df))} kunjungan", delta=d_pengunjung),
        dict(ikon="💰", label="Total Pendapatan Tiket", nilai=rupiah(total_pendapatan),
             ket=f"{rupiah(total_pendapatan / max(total_pengunjung, 1))} per pengunjung", delta=d_pendapatan),
        dict(ikon="🎯", label="Saluran Terefektif", nilai=saluran_top, kecil=len(saluran_top) > 14,
             ket=f"{angka_id(pengunjung_top)} pengunjung ({pengunjung_top / total_pengunjung:.0%})"),
        dict(ikon="⭐", label="Rata-rata Kepuasan", nilai=f"{rata_puas:.1f} / 5.0" if pd.notna(rata_puas) else "Belum ada data",
             kecil=pd.isna(rata_puas), ket=ket_puas),
    ])
    st.caption(ket_banding)
    tab1, tab2, tab_peta, tab_survei, tab3 = st.tabs(["📈 Tren & Demografi", "🎯 Efektivitas Pemasaran", "🗺️ Peta Asal Pengunjung",
                                                       "⭐ Survei Kepuasan", "📑 Tabel Data & Ekspor"])

    # ---- Tab 1: tren dan demografi ----
    with tab1:
        kiri, kanan = st.columns([3, 2])
        with kiri:
            gran = st.radio("Tampilan tren", ["Harian", "Mingguan", "Bulanan"], horizontal=True, index=2)
            if gran == "Harian":
                periode = df["Tanggal"].dt.normalize()
            elif gran == "Mingguan":
                periode = df["Tanggal"].dt.to_period("W").dt.start_time
            else:
                periode = df["Tanggal"].dt.to_period("M").dt.start_time
            tren = df.groupby(periode)["Jumlah_Pengunjung"].sum().reset_index()
            tren.columns = ["Periode", "Pengunjung"]
            fig = px.line(tren, x="Periode", y="Pengunjung", markers=True, title=f"Tren jumlah pengunjung ({gran.lower()})",
                          color_discrete_sequence=[TERAKOTA])
            if gran == "Harian" and len(tren) >= 7:
                tren["Rata-rata 7 titik"] = tren["Pengunjung"].rolling(7, min_periods=1).mean()
                fig.add_scatter(x=tren["Periode"], y=tren["Rata-rata 7 titik"], mode="lines",
                                name="Rata-rata 7 titik", line=dict(color=EMAS, width=3))
            fig.update_traces(fill="tozeroy", fillcolor="rgba(139,58,43,0.08)", selector=dict(mode="lines+markers"))
            fig.update_traces(hovertemplate="%{x|%d %b %Y}<br>%{y:,.0f} orang")
            puncak = tren.loc[tren["Pengunjung"].idxmax()]   # tandai titik tertinggi agar langsung terlihat
            fig.add_scatter(x=[puncak["Periode"]], y=[puncak["Pengunjung"]], mode="markers+text", text=["Puncak"],
                            textposition="top center", hoverinfo="skip", showlegend=False,
                            marker=dict(size=13, color=EMAS, line=dict(color=TERAKOTA, width=2)))
            fig.update_layout(yaxis_title="Jumlah pengunjung", xaxis_title=None, showlegend=False)
            tampil_grafik(fig)
        with kanan:
            kat = df.groupby("Kategori_Pengunjung")["Jumlah_Pengunjung"].sum().reset_index()
            fig = px.pie(kat, names="Kategori_Pengunjung", values="Jumlah_Pengunjung", hole=0.55,
                         title="Proporsi kategori pengunjung", color_discrete_sequence=WARNA_GRAFIK, labels=LABEL_GRAFIK)
            fig.update_traces(textinfo="percent", hovertemplate="%{label}<br>%{value:,.0f} orang (%{percent})")
            fig.update_layout(legend=dict(orientation="h", y=-0.15))
            fig.add_annotation(text=f"<b>{angka_id(kat['Jumlah_Pengunjung'].sum())}</b><br>pengunjung", x=0.5, y=0.5,
                               showarrow=False, font=dict(size=14, color=KAYU))
            tampil_grafik(fig)

    # ---- Tab 2: efektivitas pemasaran ----
    with tab2:
        ringkas = (df.groupby("Saluran_Pemasaran")
                   .agg(Pengunjung=("Jumlah_Pengunjung", "sum"), Pendapatan=("Total_Pendapatan", "sum"))
                   .reset_index())
        kiri, kanan = st.columns(2)
        with kiri:
            urut = ringkas.sort_values("Pengunjung", ascending=False)
            fig = px.bar(urut, x="Saluran_Pemasaran", y="Pengunjung", text="Pengunjung",
                         title="Jumlah pengunjung per saluran pemasaran", color_discrete_sequence=[TERAKOTA], labels=LABEL_GRAFIK)
            fig.update_traces(texttemplate="%{text:,.0f}", textposition="outside", cliponaxis=False)
            fig.update_layout(xaxis_title=None, yaxis_title="Jumlah pengunjung")
            fig.update_xaxes(categoryorder="array", categoryarray=urut["Saluran_Pemasaran"])
            tampil_grafik(fig)
        with kanan:
            urut = ringkas.sort_values("Pendapatan", ascending=False)
            fig = px.bar(urut, x="Saluran_Pemasaran", y="Pendapatan", title="Total pendapatan per saluran pemasaran",
                         color_discrete_sequence=[EMAS], labels=LABEL_GRAFIK)
            fig.update_traces(hovertemplate="%{x}<br>Rp %{y:,.0f}")
            fig.update_layout(xaxis_title=None, yaxis_title="Pendapatan (Rp)")
            fig.update_xaxes(categoryorder="array", categoryarray=urut["Saluran_Pemasaran"])
            tampil_grafik(fig)

    # ---- Tab peta: asal kota ----
    with tab_peta:
        tab_peta_asal(df)

    # ---- Tab survei kepuasan mandiri ----
    with tab_survei:
        tab_survei_dashboard()

    # ---- Tab 3: tabel dan ekspor ----
    with tab3:
        cari = st.text_input("Cari di semua kolom teks", placeholder="Contoh: Instagram, Surabaya, Edukasi")
        tabel = df.copy()
        if cari.strip():
            cocok = np.zeros(len(tabel), dtype=bool)
            for kolom in ["Kategori_Pengunjung", "Saluran_Pemasaran", "Asal_Kota"]:
                cocok |= tabel[kolom].str.contains(cari.strip(), case=False, na=False, regex=False).to_numpy()
            tabel = tabel[cocok]
        st.caption(f"{angka_id(len(tabel))} baris. Klik judul kolom untuk mengurutkan.")
        tampil = tabel.copy()
        tampil["Tanggal"] = tampil["Tanggal"].dt.date
        tampil_tabel(rapikan_nama_kolom(tampil), hide_index=True, height=440,
                     column_config=konfigurasi_tabel_kunjungan(dengan_tanggal=True))
        ekspor = tabel.copy()
        ekspor["Tanggal"] = ekspor["Tanggal"].dt.strftime("%Y-%m-%d")
        unduh_csv = ekspor.to_csv(index=False).encode("utf-8-sig")   # utf-8-sig agar terbaca benar di Excel
        penyangga = io.BytesIO()
        with pd.ExcelWriter(penyangga, engine="openpyxl") as penulis:
            ekspor.to_excel(penulis, index=False, sheet_name="Laporan_Kunjungan")
        d1, d2, _ = st.columns([1, 1, 3])
        d1.download_button("⬇️ Unduh Excel", penyangga.getvalue(), "laporan_kunjungan.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        d2.download_button("⬇️ Unduh CSV", unduh_csv, "laporan_kunjungan.csv", mime="text/csv")


# ---------- Peta asal pengunjung ----------
def koordinat_kota(ringkas: pd.DataFrame) -> pd.DataFrame:
    """Menambah kolom Lat dan Lon dari KOORDINAT_KOTA. Kota tanpa koordinat (dan 'Mancanegara') diberi NaN."""
    hasil = ringkas.copy()
    hasil["Lat"] = hasil["Asal_Kota"].map(lambda k: KOORDINAT_KOTA.get(k, (np.nan, np.nan))[0])
    hasil["Lon"] = hasil["Asal_Kota"].map(lambda k: KOORDINAT_KOTA.get(k, (np.nan, np.nan))[1])
    return hasil


def kota_unggulan(kota: pd.DataFrame) -> dict:
    """
    Tiga cerita dari ringkasan per kota domestik: `terbanyak` (pengunjung terbanyak), `terbesar` (rata-rata rombongan terbesar,
    minimal 3 kunjungan), dan `potensi` (rombongan besar tetapi kunjungan masih sedikit: kandidat promosi). Nilai None bila
    datanya belum cukup untuk menyimpulkan.
    """
    hasil = {"terbanyak": None, "terbesar": None, "potensi": None}
    if kota.empty:
        return hasil
    hasil["terbanyak"] = kota.sort_values("Pengunjung", ascending=False).iloc[0]
    layak = kota[kota["Kunjungan"] >= 3]
    if not layak.empty:
        hasil["terbesar"] = layak.sort_values("Rata_per_Kunjungan", ascending=False).iloc[0]
    if len(layak) >= 4:
        kandidat = layak[(layak["Rata_per_Kunjungan"] >= layak["Rata_per_Kunjungan"].median())
                         & (layak["Kunjungan"] <= layak["Kunjungan"].median())]
        if not kandidat.empty:
            hasil["potensi"] = kandidat.sort_values("Rata_per_Kunjungan", ascending=False).iloc[0]
    return hasil


def buat_peta_asal(kota: pd.DataFrame, ukuran: str) -> go.Figure:
    """
    Peta gelembung asal pengunjung: ukuran dan warna mengikuti `ukuran`, garis tipis menghubungkan tiap kota ke desa.
    `kota` harus sudah memuat Lat/Lon (tanpa NaN). Memakai Scattermap (plotly >= 5.24) dan jatuh ke Scattermapbox di versi lama.
    """
    kolom = {"Pengunjung": "Pengunjung", "Pendapatan": "Pendapatan", "Rata-rata rombongan": "Rata_per_Kunjungan"}[ukuran]
    nilai = kota[kolom].astype(float)
    maks = float(nilai.max()) or 1.0
    titik = 11 + 36 * np.sqrt(nilai / maks)   # luas gelembung sebanding dengan nilai
    baru = hasattr(go, "Scattermap")
    Titik = go.Scattermap if baru else go.Scattermapbox
    garis_lat, garis_lon = [], []
    for lat, lon in zip(kota["Lat"], kota["Lon"]):
        garis_lat += [lat, KOORDINAT_DESA[0], None]
        garis_lon += [lon, KOORDINAT_DESA[1], None]
    urutan = kota["Pengunjung"].rank(method="first", ascending=False)
    label = [k if r <= 6 else "" for k, r in zip(kota["Asal_Kota"], urutan)]
    fig = go.Figure()
    fig.add_trace(Titik(lat=garis_lat, lon=garis_lon, mode="lines", line=dict(width=1.4, color="rgba(139,58,43,0.30)"),
                        hoverinfo="skip", showlegend=False))
    fig.add_trace(Titik(
        lat=kota["Lat"], lon=kota["Lon"], mode="markers+text", text=label, textposition="top center",
        textfont=dict(size=12, color=COKELAT_TUA),
        customdata=np.column_stack([kota["Asal_Kota"], kota["Pengunjung"], kota["Kunjungan"], kota["Porsi_Pengunjung"] * 100,
                                    kota["Rata_per_Kunjungan"], kota["Pendapatan"]]),
        hovertemplate=("<b>%{customdata[0]}</b><br>%{customdata[1]:,.0f} pengunjung (%{customdata[3]:.1f}% dari domestik)<br>"
                       "%{customdata[2]:,.0f} kunjungan, rata-rata %{customdata[4]:.1f} orang<br>Rp %{customdata[5]:,.0f}<extra></extra>"),
        marker=dict(size=titik, color=nilai, colorscale=SKALA_PANAS, cmin=0, cmax=maks, opacity=0.88, showscale=True,
                    colorbar=dict(title=dict(text=ukuran, font=dict(size=11)), thickness=10, len=0.55, tickfont=dict(size=10))),
        showlegend=False))
    fig.add_trace(Titik(lat=[KOORDINAT_DESA[0]], lon=[KOORDINAT_DESA[1]], mode="markers+text", text=["Bejijong"],
                        textposition="bottom center", textfont=dict(size=12, color=TERAKOTA), hovertemplate="<b>Desa Wisata Bejijong</b><extra></extra>",
                        marker=dict(size=17, color=COKELAT_TUA, opacity=1), showlegend=False))
    semua_lat = list(kota["Lat"]) + [KOORDINAT_DESA[0]]
    semua_lon = list(kota["Lon"]) + [KOORDINAT_DESA[1]]
    pusat = dict(lat=(min(semua_lat) + max(semua_lat)) / 2, lon=(min(semua_lon) + max(semua_lon)) / 2)
    bentang = max(max(semua_lon) - min(semua_lon), (max(semua_lat) - min(semua_lat)) * 1.6, 0.4)
    zoom = float(np.clip(np.log2(1125 / (bentang * 1.4)), 3.0, 9.5))
    tata = dict(style="carto-positron", center=pusat, zoom=zoom)
    if baru:   # plotly >= 5.24: Scattermap memakai layout.map; versi lama: Scattermapbox memakai layout.mapbox
        fig.update_layout(map=tata)
    else:
        fig.update_layout(mapbox=tata)
    fig.update_layout(height=520, margin=dict(l=0, r=0, t=0, b=0))
    return fig


def tab_peta_asal(df: pd.DataFrame) -> None:
    """Tab peta: sebaran asal kota, cerita potensi promosi, dan tabel peringkat kota."""
    ringkas = ringkas_per(df, "Asal_Kota")
    luar = ringkas[ringkas["Asal_Kota"] == "Mancanegara"]
    domestik = ringkas[ringkas["Asal_Kota"] != "Mancanegara"]
    peta = koordinat_kota(domestik)
    tak_terpetakan = peta[peta["Lat"].isna()]
    peta = peta.dropna(subset=["Lat", "Lon"])
    if peta.empty:
        st.info("Belum ada kunjungan dari kota domestik yang koordinatnya dikenal. Tambahkan kota baru ke KOORDINAT_KOTA di app.py bila perlu.")
        return
    cerita = kota_unggulan(domestik)
    total_dom = max(int(domestik["Pengunjung"].sum()), 1)
    kartu = []
    if cerita["terbanyak"] is not None:
        c = cerita["terbanyak"]
        kartu.append(dict(ikon="📍", label="Kota asal terbanyak", nilai=str(c["Asal_Kota"]), kecil=len(str(c["Asal_Kota"])) > 14,
                          ket=f"{angka_id(c['Pengunjung'])} orang ({c['Pengunjung'] / total_dom:.0%} domestik)"))
    c = cerita["terbesar"]
    kartu.append(dict(ikon="👨‍👩‍👧‍👦", label="Rombongan terbesar", nilai=str(c["Asal_Kota"]) if c is not None else "Belum cukup data",
                      kecil=c is not None and len(str(c["Asal_Kota"])) > 14,
                      ket=f"rata-rata {c['Rata_per_Kunjungan']:.1f} orang per kunjungan" if c is not None else "butuh minimal 3 kunjungan per kota"))
    c = cerita["potensi"]
    kartu.append(dict(ikon="🎯", label="Potensi promosi", nilai=str(c["Asal_Kota"]) if c is not None else "Belum cukup data",
                      kecil=c is not None and len(str(c["Asal_Kota"])) > 14,
                      ket=(f"rombongan besar ({c['Rata_per_Kunjungan']:.1f} orang), baru {angka_id(c['Kunjungan'])} kunjungan"
                           if c is not None else "butuh minimal 4 kota dengan 3 kunjungan")))
    baris_kpi(kartu)
    ukuran = st.radio("Ukuran gelembung", ["Pengunjung", "Pendapatan", "Rata-rata rombongan"], horizontal=True, key="ukuran_peta")
    tampil_grafik(buat_peta_asal(peta, ukuran))
    catatan = ["Garis menghubungkan tiap kota ke desa. Titik gelap adalah lokasi perkiraan Desa Wisata Bejijong."]
    if not luar.empty:
        catatan.append(f"Wisatawan mancanegara ({angka_id(luar.iloc[0]['Pengunjung'])} orang) tidak digambar di peta ini.")
    if not tak_terpetakan.empty:
        catatan.append("Kota belum punya koordinat dan tidak tampil di peta: " + ", ".join(tak_terpetakan["Asal_Kota"].astype(str)) +
                       ". Tambahkan ke KOORDINAT_KOTA di app.py.")
    catatan.append("Peta dasar dimuat dari internet (Carto/OpenStreetMap), jadi peta tidak tampil bila perangkat sedang offline; peringkat dan tabel di bawah tetap tersedia.")
    st.caption(" ".join(catatan))
    kolom_nilai = {"Pengunjung": "Pengunjung", "Pendapatan": "Pendapatan", "Rata-rata rombongan": "Rata_per_Kunjungan"}[ukuran]
    peringkat = peta.sort_values(kolom_nilai, ascending=False).head(10).iloc[::-1]
    fig = px.bar(peringkat, x=kolom_nilai, y="Asal_Kota", orientation="h", text=kolom_nilai, color_discrete_sequence=[TERAKOTA],
                 title=f"10 kota asal teratas ({ukuran.lower()})")
    fig.update_traces(texttemplate="%{text:,.0f}" if ukuran != "Rata-rata rombongan" else "%{text:.1f}", textposition="outside", cliponaxis=False,
                      hovertemplate="%{y}: %{x:,.1f}<extra></extra>")
    fig.update_layout(xaxis_title=None, yaxis_title=None, height=max(260, 34 * len(peringkat) + 90))
    tampil_grafik(fig)
    tabel = domestik.copy()
    tampil_tabel(pd.DataFrame({
        "Kota asal": tabel["Asal_Kota"], "Kunjungan": tabel["Kunjungan"], "Pengunjung": tabel["Pengunjung"].astype(int),
        "Porsi domestik": (tabel["Porsi_Pengunjung"] * 100).round(1), "Rata-rata rombongan": tabel["Rata_per_Kunjungan"].round(1),
        "Pendapatan (Rp)": tabel["Pendapatan"].round(0).astype(int),
    }), hide_index=True, column_config={
        "Porsi domestik": st.column_config.NumberColumn(format="%.1f%%"),
        "Pendapatan (Rp)": st.column_config.NumberColumn(format="Rp %d"),
    })


# ---------- Survei kepuasan: tab di dashboard ----------
def tautan_survei(url: str) -> str | None:
    """
    Alamat halaman survei publik dari alamat aplikasi, atau None bila bukan alamat http(s) yang masuk akal. Dibangun ulang
    dari nama host dan port yang sudah divalidasi (info login, query, dan fragmen dibuang), jadi isian ngawur tidak
    pernah sampai ke QR Code atau ke halaman.
    """
    url = (url or "").strip()
    if not url or re.search(r"[\s\"'<>\\]", url):
        return None
    bagian = urlsplit(url if "://" in url else "https://" + url)
    try:
        host, port = bagian.hostname, bagian.port
    except ValueError:   # port bukan angka, misalnya 'javascript:alert(1)'
        return None
    if bagian.scheme not in ("http", "https") or not host or not re.fullmatch(r"(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)*[a-z0-9](?:[a-z0-9-]*[a-z0-9])?", host):
        return None
    if "." not in host and host != "localhost":
        return None
    return f"{bagian.scheme}://{host}{f':{port}' if port else ''}{bagian.path.rstrip('/')}/?survei=1"


def bintang_html(n: float) -> str:
    n = int(round(n))
    return "★" * n + "☆" * (5 - n)


POLA_NAMA_HOST = r"(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)*[a-z0-9](?:[a-z0-9-]*[a-z0-9])?"
MAKS_PANJANG_TAUTAN_FORM = 800   # batas wajar agar QR tetap mudah dipindai dan poster tidak kebanjiran teks


def tautan_google_form(url: str) -> str | None:
    """
    Tautan Google Form APA ADANYA (path, query, dan fragmen tidak diubah, dan tidak ditambah /?survei=1). Mengembalikan None
    bila bukan alamat http(s) yang sah: harus diawali http:// atau https://, tanpa spasi atau tanda kutip, dengan nama situs yang benar.
    """
    url = (url or "").strip()
    if not re.fullmatch(r"https?://[^\s\"'<>\\]+", url, flags=re.IGNORECASE) or len(url) > MAKS_PANJANG_TAUTAN_FORM:
        return None
    bagian = urlsplit(url)
    try:
        host, port = bagian.hostname, bagian.port   # membaca port memicu ValueError bila bukan angka atau di luar jangkauan
    except ValueError:
        return None
    if port == 0 or "@" in bagian.netloc:   # info login di depan nama situs dipakai untuk menyamar (https://forms.gle@situs-lain); tautan form asli tidak memilikinya
        return None
    if not host or not re.fullmatch(POLA_NAMA_HOST, host) or ("." not in host and host != "localhost"):
        return None
    return url


PUSTAKA_PENDUKUNG = [   # (nama untuk pip, nama modul, kegunaan)
    ("segno", "segno", "QR Code survei, struk, dan poster"),
    ("Pillow", "PIL", "Struk PNG dan poster QR"),
    ("fpdf2", "fpdf", "Laporan bulanan PDF"),
    ("SQLAlchemy", "sqlalchemy", "Koneksi database"),
    ("psycopg2-binary", "psycopg2", "Driver PostgreSQL / Supabase"),
    ("openpyxl", "openpyxl", "Excel .xlsx (baca dan tulis)"),
    ("xlrd", "xlrd", "Excel lama .xls"),
]


def status_pustaka() -> list[dict]:
    """Daftar pustaka pendukung: terpasang atau tidak di Python yang SEDANG menjalankan aplikasi, beserta versinya."""
    hasil = []
    for nama_pip, modul, guna in PUSTAKA_PENDUKUNG:
        try:
            ada = importlib.util.find_spec(modul) is not None
        except (ImportError, ValueError):
            ada = False
        versi = "-"
        if ada:
            try:
                versi = _metadata.version(nama_pip)
            except _metadata.PackageNotFoundError:
                versi = "terpasang"
        hasil.append({"Pustaka": nama_pip, "Status": "✅ Terpasang" if ada else "❌ Belum terpasang", "Versi": versi, "Dipakai untuk": guna})
    return hasil


def perintah_pasang(nama_pip: list[str]) -> str:
    """Perintah pip yang memakai Python yang sama dengan aplikasi ini (menghindari salah pasang di Python lain)."""
    return f'"{sys.executable}" -m pip install ' + " ".join(nama_pip)


def _png_qr(teks: str, skala: int = 8) -> bytes | None:
    """PNG kode QR: lewat dokumen.py, atau langsung lewat segno bila dokumen.py bermasalah. None bila segno memang tidak ada."""
    if dokumen is not None and getattr(dokumen, "ADA_QR", False):
        try:
            return dokumen.qr_png(teks, skala=skala)
        except Exception:   # noqa: BLE001 - lanjut ke cadangan di bawah
            pass
    if _segno_langsung is not None and teks:
        penyangga = io.BytesIO()
        _segno_langsung.make(teks, error="m").save(penyangga, kind="png", scale=skala, border=2, dark="#3B2620", light="#FFFFFF")
        return penyangga.getvalue()
    return None


def _pesan_qr_tidak_tersedia() -> None:
    """Penjelasan konkret mengapa QR tidak tampil dan perintah yang harus dijalankan, bukan sekadar 'belum terpasang'."""
    if dokumen is None:
        st.warning(f"Modul dokumen.py gagal dimuat ({GALAT_DOKUMEN or 'tidak ditemukan'}). Pastikan dokumen.py berada di folder yang sama dengan app.py.")
    if _segno_langsung is None:
        if importlib.util.find_spec("segno") is None:
            st.warning("QR Code belum bisa dibuat karena pustaka **segno** belum terpasang di Python yang menjalankan aplikasi ini. "
                       "Buka Command Prompt, jalankan perintah berikut, lalu hentikan Streamlit (Ctrl+C) dan jalankan ulang:")
            st.code(perintah_pasang(["segno", "Pillow", "fpdf2"]), language="bash")
        else:
            st.warning(f"Pustaka segno terpasang tetapi gagal dimuat ({GALAT_SEGNO}). Coba pasang ulang: `{perintah_pasang(['--upgrade', 'segno'])}`")
    st.caption("Sementara itu, tautan di atas tetap bisa dibagikan. Status semua pustaka ada di Pengaturan > Tentang Aplikasi > Pemeriksa pustaka.")


def _tampilkan_qr(tautan: str, penjelasan: str, kunci: str, nama_berkas: str, **opsi_poster: str) -> None:
    """Pratinjau QR (skala 8), poster PNG siap cetak, dan tombol unduhnya. Dipakai oleh kedua jenis tautan QR."""
    qr = _png_qr(tautan, skala=8)
    if not qr:
        _pesan_qr_tidak_tersedia()
        return
    poster = None
    if dokumen is not None:
        try:
            poster = dokumen.buat_poster_qr_png(tautan, **opsi_poster)   # butuh Pillow; bila gagal, QR saja tetap tampil
        except Exception:   # noqa: BLE001
            poster = None
    if poster is None:
        st.caption(f"Poster siap cetak tidak tersedia karena dokumen.py gagal dimuat ({GALAT_DOKUMEN or 'tidak ditemukan'}); QR di bawah tetap bisa diunduh."
                   if dokumen is None else "Poster siap cetak butuh pustaka Pillow (`pip install Pillow`); QR di bawah tetap bisa diunduh.")
    kiri, kanan = st.columns([1, 2])
    kiri.image(qr, width=200)
    kanan.markdown(penjelasan)
    if poster:
        kanan.download_button("⬇️ Unduh poster QR (PNG, siap cetak)", poster, f"poster_{nama_berkas}.png", mime="image/png", key=f"unduh_poster_{kunci}")
    kanan.download_button("⬇️ Unduh QR saja (PNG)", qr, f"qr_{nama_berkas}.png", mime="image/png", key=f"unduh_qr_{kunci}")


def _kunci_versi(dasar: str, tersimpan: str) -> str:
    """
    Kunci widget yang ikut berubah bila nilai tersimpan berubah. Widget ber-key mengabaikan `value=` selama state-nya masih ada di
    session_state, jadi tanpa ini kotak isian bisa tetap menampilkan nilai lama setelah Pengaturan diubah. Dengan kunci baru,
    Streamlit membuat widget baru yang awalnya berisi nilai tersimpan, sedangkan ketikan pengguna tetap aman selama nilai tersimpan sama.
    """
    return f"{dasar}_{hashlib.sha1(tersimpan.encode('utf-8')).hexdigest()[:8]}"


def _keterangan_tersimpan(masukan: str, tersimpan: str) -> None:
    """Satu baris yang menjelaskan hubungan isian di layar dengan nilai yang tersimpan di Pengaturan."""
    if tersimpan and masukan.strip() == tersimpan:
        st.caption("✅ Memakai tautan yang tersimpan di Pengaturan > Tarif & Target.")
    elif tersimpan:
        st.caption("✏️ Isian ini hanya berlaku di layar ini dan belum disimpan. Tautan yang tersimpan di Pengaturan: "
                   f"`{tersimpan}`. Muat ulang halaman untuk mengembalikannya.")
    elif masukan.strip():
        st.caption("✏️ Isian ini hanya berlaku di layar ini. Admin dapat menyimpannya permanen di Pengaturan > Tarif & Target.")


def bagian_qr_survei() -> None:
    """
    Pembuat QR untuk pintu keluar, dua jenis tautan: Google Form review (tautan dipakai apa adanya) atau halaman survei
    bawaan aplikasi (alamat aplikasi + /?survei=1). Hasilnya berupa pratinjau QR, unduhan QR, dan poster PNG siap cetak.
    """
    st.markdown("##### 🖨️ QR Code untuk pintu keluar")
    pengaturan = muat_pengaturan()   # sekali per tampilan: kedua kotak isian dan keterangannya memakai potret yang sama
    jenis = st.radio("Jenis tautan QR", ["Google Form Review", "Survei Bawaan Aplikasi"], horizontal=True, key="jenis_qr_survei")

    if jenis == "Google Form Review":
        tersimpan_form = pengaturan["url_google_form"]
        masukan = st.text_input("Tautan Google Form", value=tersimpan_form, placeholder="https://forms.gle/...",
                                key=_kunci_versi("url_google_form", tersimpan_form),
                                help="Salin dari tombol Kirim > ikon tautan di Google Form. Tautan dipakai apa adanya, tanpa tambahan apa pun. "
                                     "Admin dapat menyimpannya permanen di Pengaturan > Tarif & Target.")
        _keterangan_tersimpan(masukan, tersimpan_form)
        if not masukan.strip():
            st.info("Tempel tautan Google Form review (contoh https://forms.gle/xxxxxxxx) agar QR Code dapat dibuat.")
            return
        url_form = tautan_google_form(masukan)
        if url_form is None:
            if not re.match(r"(?i)https?://", masukan.strip()):
                st.error("Tautan harus diawali http:// atau https://. Salin ulang tautan lengkap dari Google Form.")
            else:
                st.error(f"Tautan tidak valid. Pastikan tanpa spasi atau tanda kutip, nama situsnya benar, dan panjangnya tidak lebih dari {MAKS_PANJANG_TAUTAN_FORM} karakter.")
            return
        host = (urlsplit(url_form).hostname or "").lower()
        if host != "forms.gle" and host != "docs.google.com" and not host.endswith(".google.com"):
            st.warning("Alamat ini bukan tautan Google Form (biasanya forms.gle/... atau docs.google.com/forms/...). Pastikan sudah benar sebelum dicetak.")
        st.code(url_form, language=None)
        st.caption("Agar pengunjung bisa mengisi tanpa akun, jangan batasi form ke pengguna tertentu atau ke satu jawaban per akun Google. Uji dulu dengan memindai QR-nya.")
        _tampilkan_qr(url_form, "Cetak poster ini dan tempel di pintu keluar. Pengunjung memindai dengan kamera ponsel lalu mengisi Google Form review.",
                      "google_form", "google_form_bejijong",
                      subjudul="Pindai kode ini untuk mengisi ulasan singkat tentang kunjungan Anda.")
        return

    awal = pengaturan["url_aplikasi"]
    url = st.text_input("Alamat aplikasi (URL setelah di-deploy)", value=awal, placeholder="https://nama-aplikasi.streamlit.app",
                        key=_kunci_versi("url_untuk_qr", awal),
                        help="Salin dari bilah alamat peramban. Admin dapat menyimpannya permanen di Pengaturan > Tarif & Target.")
    _keterangan_tersimpan(url, awal)
    tautan = tautan_survei(url)
    if tautan is None:
        st.info("Isi alamat aplikasi yang sudah di-deploy (contoh https://bejijong.streamlit.app) agar QR Code survei dapat dibuat.")
        return
    host = (urlsplit(tautan).hostname or "").lower()
    if host in ("localhost", "127.0.0.1", "0.0.0.0") or host.startswith("192.168."):
        st.warning("Alamat ini hanya dapat dibuka dari jaringan/komputer Anda sendiri. Pakai alamat publik hasil deploy agar pengunjung bisa memindai.")
    st.code(tautan, language=None)
    _tampilkan_qr(tautan, "Cetak poster ini dan tempel di pintu keluar. Pengunjung memindai dengan kamera ponsel lalu memberi 1 sampai 5 bintang, "
                          "tanpa login dan tanpa mengetik nama.", "survei", "survei_bejijong")


def tab_survei_dashboard() -> None:
    """Tab survei: ringkasan rating, sebaran bintang, tren, ulasan terbaru, dan pembuat QR."""
    if mode_data() == "simulasi":
        st.info("Mode Simulasi tidak memakai jawaban survei asli agar tidak tercampur dengan data contoh. Matikan mode simulasi di sidebar untuk melihatnya.")
        bagian_qr_survei()
        return
    survei = baca_survei()
    if survei.empty:
        st.info("Belum ada jawaban survei. Cetak QR di bawah, tempel di pintu keluar, dan jawaban pengunjung akan muncul di sini.")
        bagian_qr_survei()
        return
    awal_bulan = hari_ini_ts().replace(day=1)
    bulan_ini = survei[survei["Tanggal"] >= awal_bulan]
    puas = float((survei["Rating"] >= 4).mean())
    baris_kpi([
        dict(ikon="⭐", label="Rating rata-rata", nilai=f"{survei['Rating'].mean():.2f} / 5", ket=f"dari {angka_id(len(survei))} responden"),
        dict(ikon="😊", label="Pengunjung puas (4–5 bintang)", nilai=persen(puas), ket=f"{angka_id(int((survei['Rating'] >= 4).sum()))} dari {angka_id(len(survei))}"),
        dict(ikon="📅", label="Responden bulan ini", nilai=angka_id(len(bulan_ini)),
             ket=f"rata-rata {bulan_ini['Rating'].mean():.2f}" if len(bulan_ini) else "belum ada bulan ini"),
        dict(ikon="💬", label="Dengan ulasan tertulis", nilai=angka_id(int(survei["Ulasan"].fillna("").str.strip().ne("").sum())), ket="komentar pengunjung"),
    ])
    kiri, kanan = st.columns(2)
    with kiri:
        sebaran = survei["Rating"].astype(int).value_counts().reindex([1, 2, 3, 4, 5], fill_value=0).reset_index()
        sebaran.columns = ["Rating", "Responden"]
        sebaran["Label"] = sebaran["Rating"].map(lambda n: f"{n} ★")
        fig = px.bar(sebaran, x="Label", y="Responden", text="Responden", title="Sebaran rating", color_discrete_sequence=[TERAKOTA])
        fig.update_traces(textposition="outside", cliponaxis=False, hovertemplate="%{x}: %{y} responden<extra></extra>")
        fig.update_layout(xaxis_title=None, yaxis_title="Jumlah responden")
        tampil_grafik(fig)
    with kanan:
        rentang = (survei["Tanggal"].max() - survei["Tanggal"].min()).days
        periode = survei["Tanggal"] if rentang < 28 else survei["Tanggal"].dt.to_period("W").dt.start_time
        tren = survei.groupby(periode)["Rating"].agg(Rata="mean", N="size").reset_index().rename(columns={"Tanggal": "Periode"})
        if len(tren) >= 2:
            fig = px.line(tren, x="Periode", y="Rata", markers=True, title="Tren rating rata-rata" + (" (harian)" if rentang < 28 else " (mingguan)"),
                          color_discrete_sequence=[EMAS], custom_data=["N"])
            fig.update_traces(hovertemplate="%{x|%d %b %Y}<br>rata-rata %{y:.2f} (%{customdata[0]} responden)<extra></extra>")
            fig.update_layout(xaxis_title=None, yaxis_title="Rating rata-rata", yaxis_range=[1, 5.2])
            tampil_grafik(fig)
        else:
            st.caption("Tren akan tampil setelah jawaban masuk pada minimal dua hari berbeda.")
    st.markdown("##### Ulasan terbaru")
    ulasan = survei[survei["Ulasan"].fillna("").str.strip() != ""].sort_values("Waktu", ascending=False).head(8)
    if ulasan.empty:
        st.caption("Belum ada pengunjung yang menulis ulasan.")
    for _, r in ulasan.iterrows():
        kategori = f" · {escape(str(r['Kategori_Pengunjung']))}" if pd.notna(r["Kategori_Pengunjung"]) else ""
        st.markdown(f'<div class="ulasan"><span class="bintang">{bintang_html(r["Rating"])}</span>'
                    f'<span class="meta">{tgl_id(r["Waktu"])}{kategori}</span><p>{escape(str(r["Ulasan"]))}</p></div>', unsafe_allow_html=True)
    st.write("")
    bagian_qr_survei()


# ---------- Halaman survei publik (tanpa login) ----------
CSS_SURVEI = f"""
<style>
  [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"] {{ display: none; }}
  .block-container {{ max-width: 620px; padding-top: 1.2rem; }}
  .sv-kepala {{ text-align: center; background: linear-gradient(120deg, {TERAKOTA}, {KAYU}); border-bottom: 5px solid {EMAS};
      border-radius: 16px; padding: 22px 20px 20px 20px; color: #FFF6EA; margin-bottom: 18px; }}
  .sv-kepala small {{ color: {EMAS}; font-weight: 700; letter-spacing: .1em; }}
  .sv-kepala h1 {{ color: #FFFFFF; font-family: var(--font-judul); font-size: 1.7rem; margin: 6px 0 4px 0; }}
  .sv-kepala p {{ color: #F1DED0; margin: 0; font-size: .95rem; }}
  .sv-terima {{ text-align: center; background: #FFFFFF; border: 1px solid var(--garis); border-top: 6px solid {EMAS};
      border-radius: 16px; padding: 28px 22px; }}
  .sv-terima .bintang {{ color: {EMAS}; font-size: 2rem; letter-spacing: 4px; }}
  .sv-terima h2 {{ color: {TERAKOTA}; margin: 8px 0; }}
  .sv-kaki {{ text-align: center; color: #8B7A70; font-size: .78rem; margin-top: 18px; }}
</style>
"""


def _param_survei() -> bool:
    """True bila alamat memuat ?survei=1 (QR di pintu keluar)."""
    try:
        nilai = st.query_params.get("survei", "")
    except Exception:   # noqa: BLE001 - Streamlit lama tanpa st.query_params
        return False
    if isinstance(nilai, (list, tuple)):
        nilai = nilai[0] if nilai else ""
    return str(nilai).strip().lower() in ("1", "true", "ya", "y")


def aksi_kirim_survei() -> None:
    """Callback tombol Kirim pada survei publik. Seluruh masukan divalidasi ulang di simpan_survei()."""
    kondisi = st.session_state
    kondisi.pop("sv_galat", None)
    pilihan = kondisi.get("sv_bintang")
    if pilihan is None:
        kondisi["sv_galat"] = "Pilih jumlah bintang terlebih dahulu."
        return
    rating = int(pilihan) + 1 if hasattr(st, "feedback") else int(pilihan)   # st.feedback memberi 0..4, radio memberi 1..5
    sisa = JEDA_SURVEI_SESI - (time.time() - kondisi.get("sv_terakhir", 0))
    if sisa > 0:
        kondisi["sv_galat"] = f"Jawaban Anda baru saja terkirim. Mohon tunggu {int(sisa) + 1} detik sebelum mengirim lagi."
        return
    if not survei_diizinkan():
        kondisi["sv_galat"] = "Sedang banyak jawaban masuk. Silakan coba lagi sebentar lagi."
        return
    berhasil, pesan = simpan_survei(rating, kondisi.get("sv_ulasan", ""), kondisi.get("sv_kategori"))
    if berhasil:
        kondisi.update(sv_selesai=True, sv_rating=rating, sv_terakhir=time.time())
    else:
        kondisi["sv_galat"] = pesan


def aksi_survei_ulang() -> None:
    """Callback: mengosongkan formulir untuk pengunjung berikutnya (mis. tablet di pintu keluar)."""
    for kunci in ("sv_selesai", "sv_rating", "sv_bintang", "sv_ulasan", "sv_kategori", "sv_galat"):
        st.session_state.pop(kunci, None)


def halaman_survei_publik() -> None:
    """Formulir survei kepuasan yang bisa dibuka siapa saja lewat QR (tanpa login): bintang 1–5, ulasan singkat, kategori opsional."""
    st.markdown(CSS_SURVEI, unsafe_allow_html=True)
    st.markdown(html_rapat("""<div class="sv-kepala"><small>DESA WISATA KAMPUNG MAJAPAHIT BEJIJONG</small>
        <h1>Bagaimana kunjungan Anda hari ini?</h1><p>Penilaian Anda membantu kami menjadi tuan rumah yang lebih baik.</p></div>"""),
                unsafe_allow_html=True)
    kondisi = st.session_state
    if kondisi.get("sv_selesai"):
        st.markdown(html_rapat(f"""<div class="sv-terima"><div class="bintang">{bintang_html(kondisi.get("sv_rating", 5))}</div>
            <h2>Terima kasih!</h2><p>Penilaian Anda sudah kami terima. Sampai jumpa lagi di Kampung Majapahit Bejijong.</p></div>"""),
                    unsafe_allow_html=True)
        st.write("")
        st.button("Isi survei untuk pengunjung lain", key="sv_ulang", on_click=aksi_survei_ulang, **lebar_penuh())
        return
    st.markdown("**Berapa bintang untuk kunjungan Anda?**")
    if hasattr(st, "feedback"):
        st.feedback("stars", key="sv_bintang")
    else:   # Streamlit < 1.38 belum punya st.feedback
        st.radio("Bintang", [1, 2, 3, 4, 5], index=None, horizontal=True, key="sv_bintang", label_visibility="collapsed",
                 format_func=lambda n: "★" * n + "☆" * (5 - n))
    st.selectbox("Anda berkunjung sebagai (opsional)", PILIHAN_KATEGORI, index=None, placeholder="Pilih salah satu", key="sv_kategori")
    st.text_area("Ulasan singkat (opsional)", max_chars=MAKS_ULASAN, height=110, key="sv_ulasan",
                 placeholder="Ceritakan pengalaman Anda: yang berkesan atau yang perlu diperbaiki.")
    st.caption("Kami tidak meminta nama atau kontak. Mohon jangan menulis data pribadi seperti nomor telepon pada ulasan.")
    st.button("Kirim penilaian", type="primary", key="sv_kirim", on_click=aksi_kirim_survei, **lebar_penuh())
    if kondisi.get("sv_galat"):
        st.error(kondisi["sv_galat"])
    st.markdown('<div class="sv-kaki">Proyek MSIB UNESA · LP3SDM Sanggar Bhagaskara</div>', unsafe_allow_html=True)


# ---------- Komponen bersama: alur CRISP-DM dan tombol pindah menu ----------
FASE_CRISP = ["Business Understanding", "Data Understanding", "Data Preparation", "Modeling", "Evaluation", "Deployment"]


def tampil_crisp(aktif: list[int]) -> None:
    """Menampilkan enam fase CRISP-DM dan menyorot fase yang dikerjakan di halaman ini (indeks mulai dari 0)."""
    chip = "".join(
        f'<span class="{"aktif" if i in aktif else ""}">{i + 1}. {nama}</span>' for i, nama in enumerate(FASE_CRISP)
    )
    st.markdown(f'<div class="crisp">{chip}</div>', unsafe_allow_html=True)


def aktifkan_simulasi() -> None:
    """Callback tombol: menyalakan Mode Simulasi Presentasi (boleh mengubah state widget toggle karena berjalan sebelum render)."""
    st.session_state["mode_simulasi"] = True
    catat_aktivitas("Mengaktifkan Mode Simulasi Presentasi")


def halaman_data_kosong() -> None:
    """Pengganti halaman analitik saat belum ada satu pun entri data asli: petunjuk langkah pertama, bukan grafik kosong."""
    mode, alasan = status_penyimpanan()
    st.markdown(html_rapat("""<div class="kartu"><h4>📭 Belum ada data kunjungan asli</h4>
        <p>Dashboard dan laporan hanya menampilkan data nyata desa agar tidak tercampur data contoh.
        Data masuk dari menu <b>Input Data Pengunjung</b> (petugas loket) dan langsung muncul di semua menu analisis.</p></div>"""),
                unsafe_allow_html=True)
    if mode != "database":
        st.warning("Database Supabase belum terhubung" + (f" ({alasan})" if alasan else "") +
                   ". Entri akan tersimpan di file CSV lokal. Isi DATABASE_URL agar data permanen (lihat SERAH_TERIMA.md).")
    st.write("")
    k1, k2, _ = st.columns([1, 1, 1])
    k1.button("➕ Mulai input data", key="kosong_ke_input", type="primary", on_click=pindah_menu, args=(MENU["input"],), **lebar_penuh())
    if simulasi_tersedia():
        k2.button("🎭 Lihat dengan Mode Simulasi", key="kosong_simulasi", on_click=aktifkan_simulasi, **lebar_penuh())
    st.caption("Punya data historis? Unggah Excel/CSV lewat panel Sumber Data & Filter di Analytics Dashboard; datanya langsung tersimpan permanen "
               "(database bila terhubung, file lokal bila belum)." + (" Mode Simulasi memakai data contoh untuk presentasi." if simulasi_tersedia() else ""))
    st.write("")
    with st.expander("🖨️ Buat QR Code survei kepuasan (tidak perlu menunggu ada data kunjungan)"):
        bagian_qr_survei()


def pindah_menu(tujuan: str) -> None:
    """
    Callback tombol pindah menu. Callback berjalan SEBELUM skrip dirender ulang, sehingga boleh
    mengubah nilai radio sidebar. Bila diubah setelah radio dibuat, Streamlit akan memunculkan error.
    """
    st.session_state["menu"] = tujuan


def navigasi_antar_menu(aktif: str) -> None:
    """
    Baris tombol di bagian bawah setiap halaman untuk berpindah menu tanpa membuka sidebar.
    Seluruh menu di dict MENU selalu tampil (7 tombol), jadi jumlahnya sama dengan sidebar di halaman mana pun.
    Menu yang sedang dibuka ditandai 📍, berwarna merah terakota solid, dan tidak bisa diklik. Semua menu lain berlatar putih
    bersih (type="secondary"); menu berikutnya yang disarankan hanya dibedakan lewat label "Lanjut: ... →", tidak diwarnai.
    """
    daftar = list(MENU.values())
    posisi = daftar.index(aktif)
    berikutnya = daftar[posisi + 1] if posisi + 1 < len(daftar) else None
    st.markdown('<div class="navbawah"></div>', unsafe_allow_html=True)
    st.markdown("##### Pindah ke menu lain")
    per_baris = 4                                    # 4 + 3 tombol untuk 7 menu
    for awal in range(0, len(daftar), per_baris):
        kolom = st.columns(per_baris)
        for kol, tujuan in zip(kolom, daftar[awal:awal + per_baris]):
            if tujuan == aktif:                      # label menu tanpa emoji depan: "🏠 Beranda" menjadi "📍 Beranda"
                kol.button("📍 " + tujuan.split(" ", 1)[1], key=f"nav_ini_{posisi}", disabled=True, **lebar_penuh())
            else:
                kol.button(f"Lanjut: {tujuan} →" if tujuan == berikutnya else tujuan, key=f"nav_{aktif}_{tujuan}",
                           on_click=pindah_menu, args=(tujuan,), type="secondary", **lebar_penuh())
    st.caption("Tombol merah bertanda 📍 adalah halaman yang sedang dibuka."
               + (f" Menu berikutnya yang disarankan: {berikutnya}." if berikutnya else ""))


# ---------- Menu 3: Eksplorasi Data (EDA) ----------
def halaman_eda() -> None:
    banner("Exploratory Data Analysis", "Eksplorasi Data (EDA)",
           "Pahami kualitas, sebaran, pola waktu, dan segmen pengunjung sebelum mengambil keputusan.")
    tampil_crisp([1, 2])
    data, sumber = data_analisis()
    df, periode = pilih_periode(data, "eda")
    if df.empty:
        st.warning("Tidak ada data pada periode ini.")
        return
    st.caption(f"{sumber} · {periode} · {angka_id(len(df))} baris · {tgl_id(df['Tanggal'].min())} sampai {tgl_id(df['Tanggal'].max())}")
    rentang_hari = (df["Tanggal"].max() - df["Tanggal"].min()).days + 1
    tab_kualitas, tab_sebaran, tab_waktu, tab_segmen = st.tabs(
        ["🧹 Kualitas Data", "📊 Sebaran", "📅 Pola Waktu", "🧩 Segmentasi"])

    # ---- Tab 1: kualitas data ----
    with tab_kualitas:
        st.caption("Fase CRISP-DM: Data Understanding dan Data Preparation. Data yang salah akan menghasilkan rekomendasi yang salah.")
        baris_kpi([
            dict(ikon="🧾", label="Jumlah baris", nilai=angka_id(len(df)), ket="catatan kunjungan"),
            dict(ikon="🗓️", label="Rentang data", nilai=f"{angka_id(rentang_hari)} hari",
                 ket=f"{tgl_id(df['Tanggal'].min())} sampai {tgl_id(df['Tanggal'].max())}"),
            dict(ikon="🕳️", label="Sel kosong", nilai=angka_id(int(df.isna().sum().sum())), ket="di seluruh kolom"),
            dict(ikon="👯", label="Baris kembar", nilai=angka_id(int(df.duplicated().sum())), ket="baris identik penuh"),
        ])
        st.write("")
        cek = periksa_kualitas(df, muat_pengaturan()["tarif"])
        bermasalah = int((cek["Baris bermasalah"] > 0).sum())
        if bermasalah == 0:
            st.success("Semua pemeriksaan aturan data lolos.")
        else:
            st.warning(f"{bermasalah} dari {len(cek)} pemeriksaan menemukan baris yang perlu dicek. "
                       "Entri petugas di luar rentang tipikal (misalnya rombongan lebih dari 50 orang) ikut terhitung di sini.")
        tampil_tabel(cek, hide_index=True)
        kiri, kanan = st.columns(2)
        with kiri:
            st.markdown("**Nilai kosong per kolom**")
            kosong = rapikan_nama_kolom(df).isna().sum().reset_index()
            kosong.columns = ["Kolom", "Kosong"]
            kosong["Persen"] = (kosong["Kosong"] / len(df) * 100).round(1)
            tampil_tabel(kosong, hide_index=True)
            if int(df["Tingkat_Kepuasan"].isna().sum()):
                st.caption("Kepuasan kosong wajar bila petugas tidak mengisi rating pada form.")
        with kanan:
            st.markdown("**Statistik deskriptif**")
            angka = ["Jumlah_Pengunjung", "Harga_Tiket_Per_Orang", "Total_Pendapatan", "Tingkat_Kepuasan"]
            stat = rapikan_nama_kolom(df[angka]).agg(["mean", "median", "min", "max", "std"]).T.round(1).reset_index()
            stat.columns = ["Kolom", "Rata-rata", "Median", "Minimum", "Maksimum", "Simpangan baku"]
            tampil_tabel(stat, hide_index=True)

    # ---- Tab 2: sebaran ----
    with tab_sebaran:
        st.caption("Fase CRISP-DM: Data Understanding. Lihat bentuk sebaran sebelum percaya pada angka rata-rata.")
        spesifikasi = [("Jumlah_Pengunjung", 12, "Ukuran rombongan per kunjungan", TERAKOTA, "Orang per kunjungan"),
                       ("Harga_Tiket_Per_Orang", 8, "Harga tiket per orang", EMAS, "Rupiah per orang"),
                       ("Tingkat_Kepuasan", 10, "Tingkat kepuasan", KAYU, "Rating (1 sampai 5)")]
        kolom_grafik = st.columns(2)
        for urutan, (kolom, bin_, judul, warna, sumbu) in enumerate(spesifikasi):
            fig = px.histogram(df.dropna(subset=[kolom]), x=kolom, nbins=bin_, title=judul, color_discrete_sequence=[warna],
                                labels=LABEL_GRAFIK)
            fig.update_layout(bargap=0.06, xaxis_title=sumbu, yaxis_title="Jumlah kunjungan")
            with kolom_grafik[urutan % 2]:
                tampil_grafik(fig)
        with kolom_grafik[1]:
            fig = px.box(df, x="Kategori_Pengunjung", y="Jumlah_Pengunjung", title="Ukuran rombongan per kategori",
                         color_discrete_sequence=[TERAKOTA], labels=LABEL_GRAFIK)
            fig.update_layout(xaxis_title=None, yaxis_title="Orang per kunjungan")
            tampil_grafik(fig)

        miring = df["Jumlah_Pengunjung"].skew()
        median, rata = df["Jumlah_Pengunjung"].median(), df["Jumlah_Pengunjung"].mean()
        if pd.notna(miring) and miring > 0.5:
            st.info(f"Ukuran rombongan condong ke kanan (rata-rata {rata:.1f}, median {median:.0f}): kebanyakan kunjungan "
                    "kecil, tetapi ada rombongan besar yang menarik rata-rata naik. Rombongan besar di sini umumnya ciri segmen "
                    "edukasi, bukan kesalahan data.")
        else:
            st.info(f"Ukuran rombongan cukup merata (rata-rata {rata:.1f}, median {median:.0f}).")

    # ---- Tab 3: pola waktu ----
    with tab_waktu:
        st.caption("Fase CRISP-DM: Data Understanding. Pola waktu menentukan kapan promosi dan kapasitas harus disiapkan.")
        bulanan = ringkas_bulanan(df)
        pembanding = pilih_bulan_pembanding(bulanan)
        indeks_puncak = pembanding["Pengunjung"].idxmax()
        bulanan["Status"] = np.where(bulanan["Lengkap"], "Bulan lengkap", "Bulan parsial")
        if len(pembanding) >= 2:
            bulanan.loc[indeks_puncak, "Status"] = "Bulan puncak"
        bulanan["Label"] = bulanan["Bulan"].map(label_bulan)
        fig = px.bar(bulanan, x="Label", y="Pengunjung", color="Status", text="Pengunjung",
                     title="Pengunjung per bulan",
                     color_discrete_map={"Bulan puncak": EMAS, "Bulan lengkap": TERAKOTA, "Bulan parsial": "#D9B8A8"})
        fig.update_traces(texttemplate="%{text:,.0f}", textposition="outside", cliponaxis=False)
        fig.update_layout(xaxis_title=None, yaxis_title="Jumlah pengunjung", legend_title_text=None)
        fig.update_xaxes(categoryorder="array", categoryarray=bulanan["Label"])
        tampil_grafik(fig)
        st.caption("Bulan parsial (awal atau akhir rentang data tidak penuh) berwarna pucat dan tidak dipakai menentukan bulan puncak.")

        if rentang_hari >= 14:
            kiri, kanan = st.columns([2, 3])
            hr = rata_per_hari_minggu(df)
            hr["Jenis"] = np.where(hr["Hari"].isin(["Sabtu", "Minggu"]), "Akhir pekan", "Hari kerja")
            with kiri:
                fig = px.bar(hr, x="Hari", y="Rata_per_Hari", color="Jenis", title="Rata-rata pengunjung per hari",
                             color_discrete_map={"Akhir pekan": EMAS, "Hari kerja": TERAKOTA}, labels=LABEL_GRAFIK)
                fig.update_layout(xaxis_title=None, yaxis_title="Pengunjung per hari", legend_title_text=None)
                fig.update_xaxes(categoryorder="array", categoryarray=NAMA_HARI)
                tampil_grafik(fig)
            with kanan:
                tmp = df.assign(Hari=df["Tanggal"].dt.day_of_week.map(lambda i: NAMA_HARI[i]),
                                Bulan=df["Tanggal"].dt.to_period("M").dt.start_time)
                piv = (tmp.pivot_table(index="Hari", columns="Bulan", values="Jumlah_Pengunjung", aggfunc="sum", fill_value=0)
                       .reindex(NAMA_HARI).fillna(0))
                fig = px.imshow(piv.to_numpy(), x=[label_bulan(c) for c in piv.columns], y=NAMA_HARI, text_auto=True,
                                aspect="auto", color_continuous_scale=SKALA_PANAS, title="Peta panas: hari x bulan")
                fig.update_layout(coloraxis_colorbar=dict(title="Pengunjung"))
                tampil_grafik(fig)
        else:
            st.info("Pola per hari membutuhkan data minimal dua minggu.")

    # ---- Tab 4: segmentasi ----
    with tab_segmen:
        st.caption("Fase CRISP-DM: Data Understanding. Segmen yang berbeda butuh pendekatan promosi yang berbeda.")
        sg = tabel_ringkas(df, "Kategori_Pengunjung", "Kategori Pengunjung")
        tampil_tabel(rapikan_angka(sg), hide_index=True)
        porsi = sg.melt(id_vars="Kategori Pengunjung", value_vars=["Porsi Pengunjung (%)", "Porsi Pendapatan (%)"],
                        var_name="Ukuran", value_name="Persen")
        fig = px.bar(porsi, x="Kategori Pengunjung", y="Persen", color="Ukuran", barmode="group",
                     title="Porsi pengunjung dibanding porsi pendapatan per segmen",
                     color_discrete_map={"Porsi Pengunjung (%)": TERAKOTA, "Porsi Pendapatan (%)": EMAS})
        fig.update_layout(xaxis_title=None, yaxis_title="Persen dari total", legend_title_text=None)
        tampil_grafik(fig)
        kiri, kanan = st.columns(2)
        with kiri:
            pivot_kota = df.pivot_table(index="Kategori_Pengunjung", columns="Asal_Kota", values="Jumlah_Pengunjung",
                                        aggfunc="sum", fill_value=0)
            fig = px.imshow(pivot_kota.to_numpy(), x=list(pivot_kota.columns), y=list(pivot_kota.index), text_auto=True,
                            aspect="auto", color_continuous_scale=SKALA_PANAS, title="Pengunjung: segmen x kota asal")
            fig.update_layout(coloraxis_showscale=False)
            tampil_grafik(fig)
        with kanan:
            pivot_saluran = df.pivot_table(index="Kategori_Pengunjung", columns="Saluran_Pemasaran",
                                           values="Jumlah_Pengunjung", aggfunc="sum", fill_value=0)
            persen_baris = pivot_saluran.div(pivot_saluran.sum(axis=1).replace(0, np.nan), axis=0).fillna(0)
            fig = px.imshow(persen_baris.to_numpy(), x=list(persen_baris.columns), y=list(persen_baris.index),
                            text_auto=".0%", aspect="auto", color_continuous_scale=SKALA_PANAS,
                            title="Saluran asal tiap segmen (% dalam segmen)")
            fig.update_layout(coloraxis_showscale=False)
            tampil_grafik(fig)

        baris_info = []
        for kategori, baris in persen_baris.iterrows():
            baris_info.append(f"- **{kategori}** paling banyak datang lewat **{baris.idxmax()}** ({persen(baris.max())} dari segmen).")
        st.markdown("**Saluran utama tiap segmen**\n\n" + "\n".join(baris_info))


# ---------- Menu 4: Rekomendasi Strategis ----------
def kartu_rekomendasi(r: dict) -> str:
    """HTML satu kartu rekomendasi. Teks di-escape karena sebagian berasal dari file unggahan pengguna."""
    prio = r["Prioritas"].lower()
    ikon, judul = r["Ikon"], escape(r["Judul"])
    temuan, aksi = escape(r["Temuan"]), escape(r["Aksi"])
    return html_rapat(f"""<div class="rekom {prio}">
        <h4>{ikon} {judul}</h4>
        <span class="chip {prio}">Prioritas {r['Prioritas']}</span>
        <p><b>Temuan:</b> {temuan}</p>
        <p class="aksi"><b>Saran tindakan:</b> {aksi}</p></div>""")


def halaman_rekomendasi() -> None:
    banner("Recommendation Engine", "Rekomendasi Strategis",
           "Saran promosi, alokasi anggaran, dan pengelolaan kapasitas yang dihitung otomatis dari data kunjungan.")
    tampil_crisp([3, 4])
    data, sumber = data_analisis()
    df, periode = pilih_periode(data, "rekomendasi")
    if df.empty:
        st.warning("Tidak ada data pada periode ini.")
        return
    st.caption(f"{sumber} · {periode} · {angka_id(len(df))} baris")
    tab_utama, tab_simulasi, tab_cara = st.tabs(["🎯 Rekomendasi Utama", "💰 Simulasi Alokasi Anggaran", "🧭 Cara Kerja & Batasan"])

    # ---- Tab 1: daftar rekomendasi ----
    with tab_utama:
        rekom = buat_rekomendasi(df)
        hitung = {p: sum(1 for r in rekom if r["Prioritas"] == p) for p in URUTAN_PRIORITAS}
        baris_kpi([
            dict(ikon="🔴", label="Prioritas tinggi", nilai=f"{hitung['Tinggi']} saran", ket="tangani lebih dulu"),
            dict(ikon="🟡", label="Prioritas sedang", nilai=f"{hitung['Sedang']} saran", ket="rencanakan bulan ini"),
            dict(ikon="🔵", label="Informasi", nilai=f"{hitung['Info']} catatan", ket="untuk diketahui"),
        ])
        st.write("")
        kolom = st.columns(2)
        for i, r in enumerate(rekom):
            kolom[i % 2].markdown(kartu_rekomendasi(r), unsafe_allow_html=True)
        unduh = pd.DataFrame(rekom)[["Prioritas", "Judul", "Temuan", "Aksi"]].to_csv(index=False).encode("utf-8-sig")
        st.download_button("⬇️ Unduh rekomendasi (CSV)", unduh, "rekomendasi_strategis.csv", mime="text/csv")

    # ---- Tab 2: simulasi alokasi anggaran ----
    with tab_simulasi:
        st.caption("Fase CRISP-DM: Modeling. Geser bobot dan ubah anggaran, hasilnya langsung dihitung ulang.")
        c1, c2 = st.columns(2)
        anggaran = c1.number_input("Total anggaran promosi periode berikutnya (Rp)", min_value=0, max_value=1_000_000_000,
                                   value=5_000_000, step=500_000)
        bobot = c2.slider("Bobot pendapatan terhadap jumlah pengunjung (%)", 0, 100, 60, 10,
                          help="100 berarti alokasi hanya mengikuti pendapatan. 0 berarti hanya mengikuti jumlah pengunjung.")
        alok = hitung_alokasi(df, anggaran, bobot / 100)
        atas = alok.iloc[0]
        baris_kpi([
            dict(ikon="🏆", label="Saluran prioritas", nilai=str(atas["Saluran_Pemasaran"]), ket=f"{persen(atas['Porsi_Usulan'])} dari anggaran"),
            dict(ikon="💸", label="Alokasi saluran prioritas", nilai=rupiah(atas["Alokasi_Rp"]), ket=f"dari anggaran {rupiah(anggaran)}"),
        ])
        st.write("")
        fig = px.bar(alok, x="Saluran_Pemasaran", y="Alokasi_Rp", color="Status", text="Alokasi_Rp",
                     title="Usulan alokasi anggaran per saluran",
                     color_discrete_map={"Prioritas": TERAKOTA, "Pertahankan": EMAS, "Uji coba kecil": NETRAL_HANGAT},
                     labels=LABEL_GRAFIK)
        fig.update_traces(texttemplate="Rp %{text:,.0f}", textposition="outside", cliponaxis=False)
        fig.update_layout(xaxis_title=None, yaxis_title="Alokasi (Rp)", legend_title_text=None)
        fig.update_xaxes(categoryorder="array", categoryarray=alok["Saluran_Pemasaran"])
        tampil_grafik(fig)
        tabel = pd.DataFrame({
            "Saluran": alok["Saluran_Pemasaran"], "Status": alok["Status"],
            "Porsi usulan (%)": (alok["Porsi_Usulan"] * 100).round(1), "Alokasi (Rp)": alok["Alokasi_Rp"],
            "Pengunjung": alok["Pengunjung"], "Pendapatan (Rp)": alok["Pendapatan"], "Kepuasan": alok["Kepuasan"],
        })
        tampil_tabel(rapikan_angka(tabel), hide_index=True)
        st.download_button("⬇️ Unduh simulasi (CSV)", tabel.to_csv(index=False).encode("utf-8-sig"),
                           "simulasi_alokasi_anggaran.csv", mime="text/csv")
        st.caption("Rumus: skor = bobot x porsi pendapatan + (1 - bobot) x porsi pengunjung, disesuaikan sedikit dengan "
                   "kepuasan saluran. Porsi anggaran = skor saluran dibagi jumlah skor seluruh saluran. Ini alat bantu "
                   "diskusi, bukan angka mutlak.")

    # ---- Tab 3: cara kerja dan batasan ----
    with tab_cara:
        st.markdown("**Cara kerja mesin rekomendasi**")
        st.markdown(
            "- Mesin membaca tujuh pola dari data: bulan puncak, hari tersibuk dan tersepi, saluran paling produktif, "
            "ketergantungan pada satu saluran, segmen paling bernilai, tingkat kepuasan, dan asal kota.\n"
            "- Tiap pola diubah menjadi temuan (angka dari data) dan saran tindakan. Aturannya berbasis ambang batas "
            "yang bisa diperiksa, sehingga setiap saran dapat ditelusuri ke angka sumbernya.\n"
            "- Prioritas tinggi dipakai untuk pola yang berdampak besar pada pendapatan atau risiko, misalnya bulan puncak "
            "atau satu saluran yang menguasai lebih dari 40% pengunjung.")
        st.markdown("**Batasan yang perlu diketahui**")
        st.markdown(
            "- Data contoh adalah simulasi. Rekomendasi baru bermakna setelah memakai data kunjungan nyata dari LP3SDM Sanggar Bhagaskara.\n"
            "- Belum ada data okupansi homestay dan paket wisata. Saran kapasitas memakai beban kunjungan harian sebagai pendekatan.\n"
            "- Pola yang terlihat adalah korelasi, bukan bukti sebab-akibat. Uji saran dalam skala kecil sebelum menambah anggaran besar.\n"
            "- Makin pendek periode analisis, makin mudah hasil berubah oleh satu rombongan besar.")
        fase = pd.DataFrame({
            "Fase CRISP-DM": FASE_CRISP,
            "Wujud di aplikasi ini": [
                "Proposal MSIB dan kebutuhan mitra (halaman Beranda)",
                "Menu Eksplorasi Data: tab Kualitas Data dan Sebaran",
                "Fungsi pembersihan data dan validasi form Input Data",
                "Mesin rekomendasi berbasis aturan dan simulasi alokasi anggaran",
                "Pembacaan hasil bersama mitra, lalu uji dengan data nyata (tahap lanjutan)",
                "Aplikasi Streamlit untuk pengguna nonteknis dan Laporan Ringkas yang bisa diunduh",
            ],
        })
        tampil_tabel(fase, hide_index=True)


# ---------- Menu 5: Laporan Ringkas ----------
def tulis_sheet(penulis, tabel: pd.DataFrame, nama: str, lebar_maks: int = 45, bungkus: bool = False) -> None:
    """Menulis satu sheet Excel dengan header terakota, lebar kolom otomatis, dan baris pertama dibekukan."""
    tabel.to_excel(penulis, sheet_name=nama, index=False)
    ws = penulis.sheets[nama]
    for sel in ws[1]:
        sel.font = Font(bold=True, color="FFFFFF")
        sel.fill = PatternFill("solid", fgColor="8B3A2B")
        sel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, kolom in enumerate(tabel.columns, start=1):
        terpanjang = max([len(str(kolom))] + [len(str(v)) for v in tabel[kolom].head(300)])
        ws.column_dimensions[get_column_letter(i)].width = min(terpanjang + 3, lebar_maks)
    if bungkus:
        for baris in ws.iter_rows(min_row=2):
            for sel in baris:
                sel.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"


def buat_excel_laporan(df: pd.DataFrame, narasi: list[dict], rekom: list[dict], periode: str, sumber: str) -> bytes:
    """Menyusun laporan Excel multi-sheet: ringkasan, tabel pendukung, rekomendasi, dan data mentah."""
    bulanan = ringkas_bulanan(df)
    per_bulan = pd.DataFrame({
        "Bulan": bulanan["Bulan"].map(lambda b: label_bulan(b, True)), "Jumlah Kunjungan": bulanan["Kunjungan"],
        "Total Pengunjung": bulanan["Pengunjung"].astype(int), "Total Pendapatan (Rp)": bulanan["Pendapatan"].round(0).astype(int),
        "Keterangan": np.where(bulanan["Lengkap"], "Bulan lengkap", "Bulan parsial"),
    })
    ringkasan = pd.DataFrame(
        [{"Bagian": "Periode", "Isi": f"{periode}: {tgl_id(df['Tanggal'].min())} sampai {tgl_id(df['Tanggal'].max())}"},
         {"Bagian": "Sumber data", "Isi": sumber},
         {"Bagian": "Dibuat oleh", "Isi": f"{st.session_state.get('nama', '-')} pada {sekarang_wib():%d-%m-%Y %H:%M}"}]
        + [{"Bagian": b["Judul"], "Isi": b["Teks"]} for b in narasi])
    data_mentah = df.copy()
    data_mentah["Tanggal"] = data_mentah["Tanggal"].dt.strftime("%Y-%m-%d")
    penyangga = io.BytesIO()
    with pd.ExcelWriter(penyangga, engine="openpyxl") as penulis:
        tulis_sheet(penulis, ringkasan, "Ringkasan", lebar_maks=110, bungkus=True)
        tulis_sheet(penulis, per_bulan, "Per_Bulan")
        tulis_sheet(penulis, tabel_ringkas(df, "Saluran_Pemasaran", "Saluran Pemasaran"), "Per_Saluran")
        tulis_sheet(penulis, tabel_ringkas(df, "Kategori_Pengunjung", "Kategori Pengunjung"), "Per_Kategori")
        tulis_sheet(penulis, tabel_ringkas(df, "Asal_Kota", "Asal Kota"), "Per_Kota")
        tulis_sheet(penulis, pd.DataFrame(rekom)[["Prioritas", "Judul", "Temuan", "Aksi"]], "Rekomendasi", lebar_maks=70, bungkus=True)
        tulis_sheet(penulis, data_mentah, "Data")
    return penyangga.getvalue()


def buat_teks_laporan(narasi: list[dict], rekom: list[dict], periode: str, sumber: str) -> str:
    """Versi teks polos dari laporan, cocok untuk ditempel ke surel atau pesan WhatsApp."""
    baris = ["LAPORAN RINGKAS KINERJA DESA WISATA", "Kampung Majapahit Bejijong · LP3SDM Sanggar Bhagaskara", "",
             f"Periode : {periode}", f"Sumber  : {sumber}", f"Dibuat  : {sekarang_wib():%d-%m-%Y %H:%M}", ""]
    for b in narasi:
        baris += [b["Judul"].upper(), b["Teks"], ""]
    baris.append("REKOMENDASI")
    for i, r in enumerate(rekom, start=1):
        baris += [f"{i}. [{r['Prioritas']}] {r['Judul']}", f"   Temuan: {r['Temuan']}", f"   Tindakan: {r['Aksi']}"]
    return "\n".join(baris) + "\n"


def teks_polos(html: str) -> str:
    """Membuang tag HTML sederhana (<b>) dari kalimat insight dan mengembalikan entitas ke karakter aslinya (untuk PDF)."""
    from html import unescape
    return unescape(re.sub(r"<[^>]+>", "", html))


def susun_laporan_bulanan(data: pd.DataFrame, awal_bulan: pd.Timestamp, sumber: str) -> dict | None:
    """
    Menyusun isi rekap bulanan untuk `awal_bulan` dari `data`: dict `laporan` (siap dipakai dokumen.buat_laporan_pdf) ditambah
    kunci `df` (baris bulan itu) untuk Excel. None bila bulan itu tidak punya data. Perbandingan memakai periode sama bulan
    sebelumnya (bulan berjalan dibandingkan tanggal 1 sampai hari ini, bulan lampau dibandingkan bulan penuh).
    """
    akhir_bulan = awal_bulan + pd.offsets.MonthEnd(0)
    df = data[(data["Tanggal"] >= awal_bulan) & (data["Tanggal"] <= akhir_bulan + pd.Timedelta(hours=23, minutes=59))].copy()
    if df.empty:
        return None
    acuan = min(akhir_bulan, tanggal_acuan(data))
    perb = bandingkan_bulan(data, acuan)
    sah, ini, lalu = perb["sah"], perb["ini"], perb["lalu"]
    survei_semua = baca_survei() if mode_data() != "simulasi" else pd.DataFrame()
    survei = survei_semua[(survei_semua["Tanggal"] >= awal_bulan) & (survei_semua["Tanggal"] <= akhir_bulan)] if len(survei_semua) else survei_semua

    def delta_teks(kunci: str) -> str:
        d = ubah_persen(ini[kunci], lalu[kunci]) if sah else None
        return f"{'naik' if d >= 0 else 'turun'} {abs(d):.0%} vs {perb['rentang_lalu']}" if d is not None else "belum ada pembanding bulan lalu"

    if len(survei):
        puas = ("Kepuasan (survei QR)", f"{survei['Rating'].mean():.1f} / 5.0", f"{angka_id(len(survei))} responden")
    elif pd.notna(ini["kepuasan"]):
        puas = ("Kepuasan", f"{ini['kepuasan']:.1f} / 5.0", "rata-rata data kunjungan")
    else:
        puas = ("Kepuasan", "Belum ada data", "isi lewat survei QR")
    kpi = [("Pengunjung", f"{angka_id(ini['pengunjung'])} orang", delta_teks("pengunjung")),
           ("Pendapatan tiket", rupiah(ini["pendapatan"]), delta_teks("pendapatan")),
           ("Rata-rata rombongan", f"{ini['rata_rombongan']:.1f} orang", f"dari {angka_id(ini['kunjungan'])} kunjungan"), puas]

    nilai_target, jenis = target_aktif(data)
    target = None
    if nilai_target > 0:
        pct = ini["pendapatan"] / nilai_target
        teks = f"{rupiah(ini['pendapatan'])} dari target {rupiah(nilai_target)} ({pct:.0%})."
        if acuan < akhir_bulan and acuan.day >= 5 and ini["pendapatan"] > 0:
            teks += f" Proyeksi akhir bulan dengan laju saat ini: {rupiah(ini['pendapatan'] / acuan.day * perb['hari_bulan'])} (estimasi linear)."
        elif acuan >= akhir_bulan:
            teks += " Target tercapai." if pct >= 1 else f" Kekurangan {rupiah(nilai_target - ini['pendapatan'])} dari target."
        if jenis == "contoh":
            teks += " Target contoh, belum ditetapkan admin."
        target = {"teks": teks, "persen": pct}

    hari = df.groupby(df["Tanggal"].dt.day)["Jumlah_Pengunjung"].sum()
    rentang = range(1, (acuan.day if acuan < akhir_bulan else akhir_bulan.day) + 1)
    grafik = {"judul": f"Pengunjung per hari, {perb['nama_ini']}", "data": [(str(h), float(hari.get(h, 0))) for h in rentang]}

    def tabel(kolom: str, judul: str, nama_kolom: str, batas: int | None = None) -> dict:
        t = tabel_ringkas(df, kolom, nama_kolom)
        if batas:
            t = t.head(batas)
        baris = [[r[nama_kolom], angka_id(r["Jumlah Kunjungan"]), angka_id(r["Total Pengunjung"]), angka_id(r["Total Pendapatan (Rp)"]),
                  f"{r['Porsi Pengunjung (%)']:.1f}%".replace(".", ",")] for _, r in t.iterrows()]
        return {"judul": judul, "kolom": [nama_kolom, "Kunjungan", "Pengunjung", "Pendapatan (Rp)", "Porsi"], "baris": baris,
                "lebar": [66, 26, 30, 38, 20], "rata": ["L", "R", "R", "R", "R"]}

    rekom: list[tuple] = []
    try:
        rekom = [(r["Prioritas"], r["Judul"], f"{r['Temuan']} Tindakan: {r['Aksi']}") for r in buat_rekomendasi(df)[:4]]
    except Exception:   # noqa: BLE001 - bulan dengan data sangat sedikit: rekomendasi dilewati, laporan tetap jadi
        rekom = []
    catatan = [f"Persentase perubahan membandingkan tanggal {perb['rentang_ini']} dengan tanggal {perb['rentang_lalu']} (periode yang sama bulan lalu)."
               if sah else "Perbandingan dengan bulan lalu belum tersedia karena data bulan lalu belum lengkap.",
               "Rekomendasi dan insight dihitung otomatis dari pola data (korelasi), bukan bukti sebab-akibat; jadikan bahan diskusi pengelola."]
    if acuan < akhir_bulan:
        catatan.append(f"Bulan ini belum selesai: data baru sampai {tgl_id(acuan)}.")
    return {
        "bulan": label_bulan(awal_bulan, True), "sumber": sumber, "simulasi": mode_data() == "simulasi", "df": df,
        "dibuat": f"{sekarang_wib():%d %b %Y %H:%M}", "dibuat_oleh": st.session_state.get("nama", "-"),
        "kpi": kpi, "target": target, "insight": [teks_polos(t) for t in buat_insight(df, perb, (nilai_target, jenis), None)],
        "grafik": grafik,
        "tabel": [tabel("Kategori_Pengunjung", "Ringkasan per kategori pengunjung", "Kategori"),
                  tabel("Saluran_Pemasaran", "Ringkasan per saluran pemasaran", "Saluran"),
                  tabel("Asal_Kota", "Ringkasan per kota asal (10 teratas)", "Kota asal", batas=10)],
        "rekomendasi": rekom, "catatan": catatan,
    }


def bagian_rekap_bulanan(data: pd.DataFrame, sumber: str) -> None:
    """Rekap bulanan siap cetak: pilih bulan, lalu unduh PDF (untuk Kepala Desa / Dinas Pariwisata) atau Excel."""
    st.subheader("🖨️ Rekap bulanan siap cetak")
    bulan = sorted({pd.Timestamp(b) for b in data["Tanggal"].dt.to_period("M").dt.start_time.unique()}, reverse=True)
    pilihan = st.selectbox("Bulan laporan", bulan, key="bulan_rekap", format_func=lambda b: label_bulan(b, True))
    laporan = susun_laporan_bulanan(data, pilihan, sumber)
    if laporan is None:
        st.info("Belum ada data pada bulan ini.")
        return
    c1, c2, c3 = st.columns([1, 1, 2])
    pdf = dokumen.buat_laporan_pdf(laporan) if dokumen is not None and dokumen.ADA_PDF else None
    nama = f"rekap_{pilihan:%Y_%m}_bejijong"
    if pdf:
        c1.download_button("📄 Unduh PDF (siap cetak)", pdf, f"{nama}.pdf", mime="application/pdf", key="unduh_rekap_pdf", type="primary", **lebar_penuh())
    else:
        c1.button("📄 PDF belum tersedia", disabled=True, key="rekap_pdf_mati", help="Jalankan: pip install fpdf2", **lebar_penuh())
    narasi = buat_narasi(laporan["df"], laporan["bulan"])
    rekom = buat_rekomendasi(laporan["df"])
    c2.download_button("📊 Unduh Excel", buat_excel_laporan(laporan["df"], narasi, rekom, laporan["bulan"], sumber), f"{nama}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="unduh_rekap_xlsx", **lebar_penuh())
    c3.caption("PDF memuat KPI beserta perubahan dari bulan lalu, progres target, insight otomatis, grafik harian, tabel per kategori/saluran/kota, "
               "rekomendasi, dan kolom tanda tangan." + (" Berlabel DATA SIMULASI karena mode simulasi aktif." if laporan["simulasi"] else ""))
    if pdf is None:
        st.caption("Pustaka PDF belum terpasang: jalankan `pip install fpdf2` lalu muat ulang aplikasi.")
    st.divider()


def halaman_laporan() -> None:
    banner("Data storytelling", "Laporan Ringkas",
           "Ringkasan eksekutif yang disusun otomatis dari data, siap dibaca pimpinan dan diunduh.")
    tampil_crisp([4, 5])
    data, sumber = data_analisis()
    bagian_rekap_bulanan(data, sumber)
    df, periode = pilih_periode(data, "laporan")
    if df.empty:
        st.warning("Tidak ada data pada periode ini.")
        return
    st.caption(f"{sumber} · {periode} · {angka_id(len(df))} baris")

    total_p, total_r = int(df["Jumlah_Pengunjung"].sum()), float(df["Total_Pendapatan"].sum())
    rata_puas = df["Tingkat_Kepuasan"].mean()
    baris_kpi([
        dict(ikon="👥", label="Total Pengunjung", nilai=f"{angka_id(total_p)} Orang", ket=f"dari {angka_id(len(df))} kunjungan"),
        dict(ikon="💰", label="Total Pendapatan Tiket", nilai=rupiah(total_r), ket="seluruh periode terpilih"),
        dict(ikon="🎟️", label="Pendapatan per Pengunjung", nilai=rupiah(total_r / max(total_p, 1)), ket="rata-rata tiket terbayar"),
        dict(ikon="⭐", label="Rata-rata Kepuasan", nilai=f"{rata_puas:.1f} / 5.0" if pd.notna(rata_puas) else "Belum ada data",
             kecil=pd.isna(rata_puas), ket="skala penilaian 1 sampai 5" if pd.notna(rata_puas) else "rating petugas kosong; pakai survei QR"),
    ])
    st.write("")

    st.subheader("Ringkasan eksekutif")
    narasi = buat_narasi(df, periode)
    for bagian in narasi:
        st.markdown(html_rapat(f'<div class="narasi"><h4>{escape(bagian["Judul"])}</h4><p>{escape(bagian["Teks"]).replace(chr(10), "<br>")}</p></div>'),
                    unsafe_allow_html=True)

    st.subheader("Tabel pendukung")
    t_bulan, t_saluran, t_kategori, t_kota = st.tabs(["Per bulan", "Per saluran", "Per kategori", "Per kota"])
    with t_bulan:
        bulanan = ringkas_bulanan(df)
        tampil_tabel(rapikan_angka(pd.DataFrame({
            "Bulan": bulanan["Bulan"].map(lambda b: label_bulan(b, True)), "Jumlah Kunjungan": bulanan["Kunjungan"],
            "Total Pengunjung": bulanan["Pengunjung"].astype(int),
            "Total Pendapatan (Rp)": bulanan["Pendapatan"].round(0).astype(int),
            "Keterangan": np.where(bulanan["Lengkap"], "Bulan lengkap", "Bulan parsial"),
        })), hide_index=True)
    with t_saluran:
        tampil_tabel(rapikan_angka(tabel_ringkas(df, "Saluran_Pemasaran", "Saluran Pemasaran")), hide_index=True)
    with t_kategori:
        tampil_tabel(rapikan_angka(tabel_ringkas(df, "Kategori_Pengunjung", "Kategori Pengunjung")), hide_index=True)
    with t_kota:
        tampil_tabel(rapikan_angka(tabel_ringkas(df, "Asal_Kota", "Asal Kota")), hide_index=True)

    st.subheader("Unduh laporan")
    rekom = buat_rekomendasi(df)
    d1, d2, _ = st.columns([1, 1, 2])
    d1.download_button("⬇️ Unduh Excel (lengkap)", buat_excel_laporan(df, narasi, rekom, periode, sumber),
                       "laporan_ringkas_bejijong.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    d2.download_button("⬇️ Unduh Teks (.txt)", buat_teks_laporan(narasi, rekom, periode, sumber).encode("utf-8"),
                       "laporan_ringkas_bejijong.txt", mime="text/plain")
    st.caption("Excel berisi sheet Ringkasan, Per_Bulan, Per_Saluran, Per_Kategori, Per_Kota, Rekomendasi, dan Data.")


# ---------- Menu 6: Input Data Pengunjung ----------
BATAS_JUMLAH, BATAS_HARGA = 500, 500_000   # batas wajar satu entri; sama dengan batas pada form dan tabel edit
JEDA_ENTRI_SAMA = 8                        # detik: entri identik dalam jeda ini dianggap klik ganda dan tidak disimpan dua kali


def siapkan_form_input() -> None:
    """Nilai awal form loket (sekali per sesi). Harga awal mengikuti tarif kategori pertama."""
    kondisi = st.session_state
    kondisi.setdefault("in_tanggal", hari_ini_wib())
    kondisi.setdefault("in_kategori", PILIHAN_KATEGORI[0])
    kondisi.setdefault("in_saluran", PILIHAN_SALURAN[0])
    kondisi.setdefault("in_kota", PILIHAN_KOTA[0])
    kondisi.setdefault("in_jumlah", 2)
    kondisi.setdefault("in_harga", muat_pengaturan()["tarif"].get(kondisi["in_kategori"], 0))
    kondisi.setdefault("in_puas", "Belum dinilai")


def aksi_ubah_kategori() -> None:
    """Callback: kategori berubah, maka harga terisi tarif resmi dan kota disesuaikan agar pasangan kategori-kota tetap sah."""
    kondisi = st.session_state
    kategori = kondisi["in_kategori"]
    kondisi["in_harga"] = muat_pengaturan()["tarif"].get(kategori, 0)
    if kategori == "Wisatawan Mancanegara":
        kondisi["in_kota"] = "Mancanegara"
    elif kondisi["in_kota"] == "Mancanegara":
        kondisi["in_kota"] = PILIHAN_KOTA[0]


def aksi_ubah_kota() -> None:
    """Callback: memilih kota 'Mancanegara' otomatis memilih kategori mancanegara (dan sebaliknya), lengkap dengan tarifnya."""
    kondisi = st.session_state
    mancanegara = kondisi["in_kota"] == "Mancanegara"
    if mancanegara and kondisi["in_kategori"] != "Wisatawan Mancanegara":
        kondisi["in_kategori"] = "Wisatawan Mancanegara"
    elif not mancanegara and kondisi["in_kategori"] == "Wisatawan Mancanegara":
        kondisi["in_kategori"] = PILIHAN_KATEGORI[0]
    else:
        return
    kondisi["in_harga"] = muat_pengaturan()["tarif"].get(kondisi["in_kategori"], 0)


def aksi_simpan_input() -> None:
    """
    Callback tombol Simpan. Memvalidasi isian, menyimpan lewat simpan_input(), lalu menyiapkan struk bernomor ID
    (session_state['struk']). Hasilnya dibaca halaman_input() pada putaran berikutnya. Callback dipakai (bukan if tombol)
    supaya kolom isian bisa dikosongkan sesudah simpan tanpa galat 'widget sudah dibuat'.
    """
    kondisi = st.session_state
    kategori, kota, saluran = kondisi["in_kategori"], kondisi["in_kota"], kondisi["in_saluran"]
    kondisi.pop("galat_input", None)
    if (kategori == "Wisatawan Mancanegara") != (kota == "Mancanegara"):
        kondisi["galat_input"] = "Kategori Wisatawan Mancanegara harus berasal dari kota 'Mancanegara', dan sebaliknya."
        return
    try:
        jumlah, harga = int(kondisi["in_jumlah"]), int(kondisi["in_harga"])
    except (TypeError, ValueError):
        kondisi["galat_input"] = "Jumlah pengunjung dan harga tiket harus berupa angka."
        return
    if not 1 <= jumlah <= BATAS_JUMLAH or not 0 <= harga <= BATAS_HARGA:
        kondisi["galat_input"] = f"Jumlah harus 1 sampai {BATAS_JUMLAH} orang dan harga 0 sampai {rupiah(BATAS_HARGA)}."
        return
    tanggal = kondisi["in_tanggal"]
    petugas = kondisi["username"]
    sidik = (str(tanggal), kategori, saluran, kota, jumlah, harga, petugas)
    sekarang = time.time()
    terakhir = kondisi.get("_entri_terakhir")
    if terakhir and terakhir[0] == sidik and sekarang - terakhir[1] < JEDA_ENTRI_SAMA:
        kondisi["galat_input"] = (f"Entri yang sama persis baru saja disimpan (kurang dari {JEDA_ENTRI_SAMA} detik lalu), "
                                  "jadi tidak disimpan dua kali. Ubah isian bila memang ada rombongan lain.")
        return
    nilai = kondisi["in_puas"]
    waktu = sekarang_wib()
    total = jumlah * harga
    baris = {
        "Tanggal": tanggal.strftime("%Y-%m-%d"), "Kategori_Pengunjung": kategori, "Saluran_Pemasaran": saluran,
        "Asal_Kota": kota, "Jumlah_Pengunjung": jumlah, "Harga_Tiket_Per_Orang": harga,
        "Total_Pendapatan": total, "Tingkat_Kepuasan": None if nilai == "Belum dinilai" else float(nilai),
        "Dicatat_Oleh": petugas, "Waktu_Input": waktu.strftime("%Y-%m-%d %H:%M:%S"),
    }
    simulasi = mode_data() == "simulasi"
    if simulasi:   # presentasi: struk contoh saja, tidak ada yang ditulis ke database atau CSV desa
        aman, info, nomor = True, "", None
        kondisi["_urut_simulasi"] = kondisi.get("_urut_simulasi", 0) + 1
        nomor_teks = f"SIMULASI-{kondisi['_urut_simulasi']:03d}"
    else:
        aman, info, nomor = simpan_input(baris)
        nomor_teks = f"ID #{nomor:05d}" if nomor is not None else f"LOKAL-{waktu:%y%m%d-%H%M%S}"
    kondisi["_entri_terakhir"] = (sidik, sekarang)
    struk = {
        "nomor": nomor_teks, "id": nomor, "tanggal": tgl_id(pd.Timestamp(tanggal)), "kategori": kategori, "saluran": saluran,
        "kota": kota, "jumlah": jumlah, "harga": harga, "harga_teks": rupiah(harga), "total": total, "total_teks": rupiah(total),
        "petugas": petugas, "waktu": waktu.strftime("%Y-%m-%d %H:%M:%S"), "aman": aman, "info": info, "simulasi": simulasi,
        "kode": f"{'SIMULASI' if simulasi else 'BEJIJONG'}|{nomor_teks.replace(' ', '')}|{baris['Tanggal']}|{jumlah}|{total}",
    }
    if dokumen is not None:   # berkas dibuat sekali di sini supaya tidak digambar ulang setiap interaksi layar
        struk["png"] = dokumen.buat_struk_png(struk, struk["kode"]) if dokumen.ADA_GAMBAR else None
    struk["qr"] = _png_qr(struk["kode"], skala=6)
    kondisi["struk"] = struk
    catat_aktivitas(f"Input data {nomor_teks}: {angka_id(jumlah)} pengunjung, {saluran}" + (" (simulasi, tidak disimpan)" if simulasi else ""))
    # siap untuk entri berikutnya: jumlah dan penilaian dikosongkan; kategori, saluran, dan kota dipertahankan karena
    # petugas biasanya mencatat beberapa rombongan berurutan dengan pola serupa
    kondisi["in_jumlah"] = 2
    kondisi["in_puas"] = "Belum dinilai"


def teks_struk(struk: dict) -> str:
    """Versi teks struk (unduhan cadangan bila Pillow/segno belum terpasang)."""
    return "\n".join([
        "BUKTI KUNJUNGAN - DESA WISATA KAMPUNG MAJAPAHIT BEJIJONG", "=" * 56, f"Nomor        : {struk['nomor']}",
        f"Tanggal      : {struk['tanggal']}", f"Kategori     : {struk['kategori']}", f"Saluran      : {struk['saluran']}",
        f"Asal kota    : {struk['kota']}", f"Pengunjung   : {struk['jumlah']} orang", f"Harga tiket  : {struk['harga_teks']}",
        f"TOTAL        : {struk['total_teks']}", f"Dicatat oleh : {struk['petugas']} ({struk['waktu']})",
        f"Kode ref.    : {struk['kode']}", "=" * 56, "Terima kasih telah berkunjung ke Bejijong."]) + "\n"


def tampil_struk(struk: dict) -> None:
    """
    Bukti Kunjungan Digital di kolom kanan halaman Input: status simpan, kartu struk bernomor urut, lalu kode QR referensi
    dan tombol unduh/tutup. Disusun vertikal agar muat di kolom sempit dan terlihat di samping form tanpa menggulir.
    """
    if struk.get("simulasi"):
        st.info(f"Mode Simulasi: ini struk contoh **{struk['nomor']}**. Data TIDAK disimpan ke database desa dan tidak masuk ke laporan.")
    elif struk["aman"]:
        st.success(f"Data berhasil disimpan sebagai **{struk['nomor']}**.")
    else:
        st.warning(f"Data tercatat sebagai **{struk['nomor']}**, tetapi {struk['info']}")
    baris = [("Tanggal kunjungan", struk["tanggal"]), ("Kategori", struk["kategori"]), ("Saluran", struk["saluran"]),
             ("Asal kota", struk["kota"]), ("Pengunjung", f"{angka_id(struk['jumlah'])} orang"),
             ("Harga tiket", struk["harga_teks"]), ("Dicatat oleh", f"{struk['petugas']} · {struk['waktu'][11:16]}")]
    isi = "".join(f'<div class="baris"><span>{escape(a)}</span><b>{escape(str(b))}</b></div>' for a, b in baris)
    st.markdown(html_rapat(f"""<div class="struk"><div class="kepala"><small>BUKTI KUNJUNGAN DIGITAL</small>
        <b>{escape(struk['nomor'])}</b></div>{isi}
        <div class="total"><span>TOTAL PEMBAYARAN</span><b>{escape(struk['total_teks'])}</b></div></div>"""), unsafe_allow_html=True)
    kolom_qr, kolom_aksi = st.columns([1, 1.25], gap="medium")
    with kolom_qr:
        if struk.get("qr"):
            st.image(struk["qr"], width=150, caption="Kode referensi kunjungan")
    with kolom_aksi:
        if struk.get("png"):
            st.download_button("⬇️ Unduh struk (PNG)", struk["png"], file_name=f"struk_{struk['nomor'].replace(' ', '').replace('#', '')}.png",
                               mime="image/png", key="unduh_struk_png", **lebar_penuh())
        st.download_button("📄 Unduh struk (teks)", teks_struk(struk), file_name="struk_kunjungan.txt", mime="text/plain",
                           key="unduh_struk_txt", **lebar_penuh())
        if st.button("Tutup struk", key="tutup_struk", **lebar_penuh()):
            st.session_state.pop("struk", None)
            st.rerun()


def _angka_aman(nilai, bawaan: int = 0) -> int:
    """int(nilai), atau `bawaan` bila kolom isian sedang kosong atau bukan angka (dipakai pratinjau agar tidak error saat petugas mengetik)."""
    try:
        return int(nilai)
    except (TypeError, ValueError):
        return bawaan


def pratinjau_transaksi() -> None:
    """
    Kartu Pratinjau Transaksi (live preview) bergaya struk dengan aksen emas. Dibaca dari session_state isian form, jadi
    ikut berubah setiap petugas mengganti tanggal, kategori, kota, saluran, jumlah, atau harga. Belum menyimpan apa pun.
    """
    kondisi = st.session_state
    tgl = kondisi.get("in_tanggal")
    jumlah, harga = _angka_aman(kondisi.get("in_jumlah")), _angka_aman(kondisi.get("in_harga"))
    baris = [("Tanggal kunjungan", tgl_id(pd.Timestamp(tgl)) if tgl else "-"), ("Kategori", kondisi.get("in_kategori", "-")),
             ("Asal kota", kondisi.get("in_kota", "-")), ("Saluran", kondisi.get("in_saluran", "-")),
             ("Rincian", f"{angka_id(jumlah)} × {rupiah(harga)}"), ("Petugas", f"@{kondisi.get('username', '-')}")]
    isi = "".join(f'<div class="baris"><span>{escape(a)}</span><b>{escape(str(b))}</b></div>' for a, b in baris)
    st.markdown(html_rapat(f"""<div class="struk pratinjau"><div class="kepala"><small>PRATINJAU TRANSAKSI</small>
        <b class="draf">Belum disimpan</b></div>{isi}
        <div class="total"><span>TOTAL PEMBAYARAN</span><b>{escape(rupiah(jumlah * harga))}</b></div>
        <p class="petunjuk">Ringkasan ini ikut berubah saat formulir diisi. Bukti kunjungan digital bernomor ID terbit
        setelah tombol <b>Simpan Data Kunjungan</b> ditekan.</p></div>"""), unsafe_allow_html=True)


# ---------- Kelola entri (khusus Admin Desa) ----------
KUNCI_GANDA = ["Tanggal", "Kategori_Pengunjung", "Saluran_Pemasaran", "Asal_Kota", "Jumlah_Pengunjung", "Harga_Tiket_Per_Orang", "Dicatat_Oleh"]


def tandai_ganda(df: pd.DataFrame) -> pd.Series:
    """
    Keterangan untuk entri yang tampak ganda: baris dengan isian identik (tanggal, kategori, saluran, kota, jumlah, harga,
    petugas) dengan baris ber-id lebih kecil. Entri pertama dianggap asli, sisanya ditandai. Hanya petunjuk, penghapusan
    tetap keputusan admin (dua rombongan kembar di hari yang sama memang mungkin).
    """
    if df.empty:
        return pd.Series(dtype=str)
    pertama = df.groupby(KUNCI_GANDA, dropna=False)["id"].transform("min")
    return pertama.where(df["id"] != pertama).map(lambda n: f"⚠ mirip #{int(n)}" if pd.notna(n) else "")


def periksa_perubahan_entri(asli: pd.DataFrame, editan: pd.DataFrame) -> tuple[list[dict], list[int], list[str]]:
    """
    Membandingkan tabel hasil edit dengan aslinya (dicocokkan lewat id). Mengembalikan (perubahan, id yang dihapus, galat).
    Baris yang ditandai Hapus tidak divalidasi. Baris yang berubah divalidasi: jumlah 1..500, harga 0..500.000, tanggal tidak
    di masa depan, kepuasan kosong atau 1..5, kategori/saluran/kota terisi, dan pasangan kategori-kota mancanegara konsisten.
    """
    asal = asli.set_index("id")
    perubahan, hapus, galat = [], [], []
    hari_ini = hari_ini_wib()
    for _, r in editan.iterrows():
        nomor = int(r["id"])
        if bool(r.get("Hapus")):
            hapus.append(nomor)
            continue
        lama = asal.loc[nomor]
        try:
            tgl = pd.Timestamp(r["Tanggal"]).date()
            jumlah, harga = int(r["Jumlah_Pengunjung"]), int(r["Harga_Tiket_Per_Orang"])
        except (TypeError, ValueError):
            galat.append(f"ID #{nomor}: tanggal, jumlah, atau harga belum terisi dengan benar.")
            continue
        puas = None if pd.isna(r["Tingkat_Kepuasan"]) else float(r["Tingkat_Kepuasan"])
        lama_tgl = pd.Timestamp(lama["Tanggal"]).date() if pd.notna(lama["Tanggal"]) else None
        lama_puas = None if pd.isna(lama["Tingkat_Kepuasan"]) else float(lama["Tingkat_Kepuasan"])
        berubah = (tgl != lama_tgl or jumlah != int(lama["Jumlah_Pengunjung"]) or harga != int(lama["Harga_Tiket_Per_Orang"])
                   or puas != lama_puas or any(str(r[k]) != str(lama[k]) for k in ("Kategori_Pengunjung", "Saluran_Pemasaran", "Asal_Kota")))
        if not berubah:
            continue
        kategori, saluran, kota = str(r["Kategori_Pengunjung"]), str(r["Saluran_Pemasaran"]), str(r["Asal_Kota"])
        masalah = []
        if tgl > hari_ini:
            masalah.append("tanggal tidak boleh di masa depan")
        if not 1 <= jumlah <= BATAS_JUMLAH:
            masalah.append(f"jumlah harus 1 sampai {BATAS_JUMLAH}")
        if not 0 <= harga <= BATAS_HARGA:
            masalah.append(f"harga harus 0 sampai {angka_id(BATAS_HARGA)}")
        if puas is not None and not 1 <= puas <= 5:
            masalah.append("kepuasan harus 1 sampai 5 atau dikosongkan")
        if not (kategori.strip() and saluran.strip() and kota.strip()) or "nan" in (kategori, saluran, kota):
            masalah.append("kategori, saluran, dan kota harus terisi")
        elif (kategori == "Wisatawan Mancanegara") != (kota == "Mancanegara"):
            masalah.append("kategori Wisatawan Mancanegara harus berpasangan dengan kota Mancanegara")
        if masalah:
            galat.append(f"ID #{nomor}: " + "; ".join(masalah) + ".")
            continue
        perubahan.append({"id": nomor, "Tanggal": tgl.strftime("%Y-%m-%d"), "Kategori_Pengunjung": kategori,
                          "Saluran_Pemasaran": saluran, "Asal_Kota": kota, "Jumlah_Pengunjung": jumlah,
                          "Harga_Tiket_Per_Orang": harga, "Tingkat_Kepuasan": puas})
    return perubahan, hapus, galat


def bagian_kelola_entri() -> None:
    """Tabel koreksi untuk Admin Desa: ubah salah ketik, tandai dan hapus entri ganda, semuanya langsung di database."""
    st.subheader("🛠️ Kelola entri")
    if mode_data() == "simulasi":
        st.info("Mode Simulasi aktif: Kelola entri disembunyikan agar data asli desa tidak terubah saat presentasi. Matikan simulasi di sidebar untuk membukanya.")
        return
    if st.session_state.get("peran") != PERAN_ADMIN:
        st.info("Koreksi salah ketik dan penghapusan entri ganda hanya bisa dilakukan oleh **Admin Desa**. "
                "Bila ada kesalahan input, hubungi admin dengan menyebutkan nomor ID pada struk.")
        return
    entri = baca_entri_db()
    if entri is None:
        st.info("Edit dan hapus langsung dari web membutuhkan database yang terhubung. Saat ini data disimpan di CSV lokal; "
                "kirim ke database lewat **Pengaturan > Kelola Data** agar bisa dikoreksi di sini.")
        return
    if entri.empty:
        st.info("Belum ada entri di database. Entri yang disimpan lewat form di atas akan muncul di sini.")
        return
    if FILE_INPUT.exists():
        st.caption("Catatan: entri yang masih berada di CSV lokal dikirim otomatis ke database, lalu tampil di tabel ini.")

    versi = st.session_state.setdefault("versi_editor_entri", 0)   # naik setelah simpan agar editor kembali bersih
    kiri, tengah, kolom_impor, kanan = st.columns([1, 1, 1.3, 1.7])
    batas = kiri.selectbox("Tampilkan entri terbaru", [25, 50, 100, 250], index=1, key=f"batas_entri_{versi}")
    hanya_ganda = tengah.checkbox("Hanya yang tampak ganda", key=f"hanya_ganda_{versi}")
    dengan_impor = False
    if _mask_impor(entri).any():
        dengan_impor = kolom_impor.checkbox("Sertakan data impor berkas", key=f"dengan_impor_{versi}",
                                            help="Baris dari Excel/CSV yang diimpor (kolom Petugas berawalan 'impor:'). Disembunyikan secara bawaan "
                                                 "agar tabel koreksi berisi entri petugas. Hapus satu berkas utuh lewat Pengaturan > Kelola Data.")
    entri = entri.copy()
    if not dengan_impor:
        entri = entri[~_mask_impor(entri)].copy()
        if entri.empty:
            st.info("Belum ada entri dari petugas. Data hasil impor berkas disembunyikan; centang **Sertakan data impor berkas** untuk mengoreksinya.")
            return
    entri["Tanggal"] = pd.to_datetime(entri["Tanggal"], errors="coerce").dt.date
    entri["Catatan"] = tandai_ganda(entri)
    jumlah_ganda = int((entri["Catatan"] != "").sum())
    kanan.caption(f"{angka_id(len(entri))} entri di database, {angka_id(jumlah_ganda)} tampak ganda. "
                  "Centang **Hapus** pada baris yang ingin dibuang, atau klik sel untuk memperbaiki isinya.")
    tampil = entri[entri["Catatan"] != ""] if hanya_ganda else entri
    tampil = tampil.sort_values("id", ascending=False).head(batas).copy()
    if tampil.empty:
        st.success("Tidak ada entri yang tampak ganda.")
        return
    tampil.insert(0, "Hapus", False)
    kolom = ["Hapus", "id", "Tanggal", "Kategori_Pengunjung", "Saluran_Pemasaran", "Asal_Kota", "Jumlah_Pengunjung",
             "Harga_Tiket_Per_Orang", "Tingkat_Kepuasan", "Total_Pendapatan", "Catatan", "Dicatat_Oleh"]
    tampil = tampil[kolom].reset_index(drop=True)

    def opsi(dasar: list[str], nama: str) -> list[str]:   # nilai lama di luar daftar (mis. diisi manual lewat Supabase) tetap tampil
        return dasar + sorted(set(tampil[nama].dropna().astype(str)) - set(dasar))

    konfigurasi = {
        "Hapus": st.column_config.CheckboxColumn("Hapus", help="Centang untuk menghapus entri ini", default=False),
        "id": st.column_config.NumberColumn("ID", format="%d", disabled=True),
        "Tanggal": st.column_config.DateColumn("Tanggal", format="DD MMM YYYY", max_value=hari_ini_wib()),
        "Kategori_Pengunjung": st.column_config.SelectboxColumn("Kategori", options=opsi(PILIHAN_KATEGORI, "Kategori_Pengunjung"), required=True),
        "Saluran_Pemasaran": st.column_config.SelectboxColumn("Saluran", options=opsi(PILIHAN_SALURAN, "Saluran_Pemasaran"), required=True),
        "Asal_Kota": st.column_config.SelectboxColumn("Asal kota", options=opsi(PILIHAN_KOTA, "Asal_Kota"), required=True),
        "Jumlah_Pengunjung": st.column_config.NumberColumn("Jumlah", min_value=1, max_value=BATAS_JUMLAH, step=1, format="%d"),
        "Harga_Tiket_Per_Orang": st.column_config.NumberColumn("Harga/orang (Rp)", min_value=0, max_value=BATAS_HARGA, step=1000, format="%d"),
        "Tingkat_Kepuasan": st.column_config.NumberColumn("Kepuasan", min_value=1, max_value=5, step=1, format="%d"),
        "Total_Pendapatan": st.column_config.NumberColumn("Total (Rp)", format="%d", disabled=True, help="Dihitung ulang otomatis saat disimpan"),
        "Catatan": st.column_config.TextColumn("Catatan", disabled=True),
        "Dicatat_Oleh": st.column_config.TextColumn("Petugas", disabled=True),
    }
    editan = st.data_editor(tampil, column_config=konfigurasi, hide_index=True, num_rows="fixed", key=f"editor_entri_{versi}",
                            **lebar_penuh())
    perubahan, hapus, galat = periksa_perubahan_entri(tampil, editan)
    yakin = True
    if hapus:
        yakin = st.checkbox(f"Saya yakin menghapus {angka_id(len(hapus))} entri (ID {', '.join('#' + str(n) for n in hapus[:8])}"
                            f"{'…' if len(hapus) > 8 else ''}). Penghapusan tidak bisa dibatalkan.", key=f"yakin_hapus_{versi}")
    for pesan in galat:
        st.error(pesan)
    if perubahan or hapus:
        st.caption(f"Menunggu disimpan: {angka_id(len(perubahan))} entri diubah, {angka_id(len(hapus))} entri dihapus.")
    simpan = st.button("💾 Simpan perubahan", type="primary", key=f"simpan_entri_{versi}", disabled=not (perubahan or hapus))
    if simpan:
        if galat:
            st.error("Perbaiki baris yang bertanda galat di atas, lalu simpan lagi. Tidak ada yang diubah.")
        elif not yakin:
            st.error("Centang kotak konfirmasi untuk menghapus entri.")
        else:
            berhasil, pesan = ubah_entri(perubahan, hapus, st.session_state["username"])
            if berhasil:
                catat_aktivitas(f"Kelola entri: {len(perubahan)} diubah, {len(hapus)} dihapus")
                st.session_state["versi_editor_entri"] = versi + 1
                st.session_state["toast"] = pesan
                st.rerun()
            else:
                st.error(pesan)


def halaman_input() -> None:
    banner("Formulir petugas", "Input Data Pengunjung",
           "Catat kunjungan harian langsung dari sini, tanpa perlu membuka Excel. Data otomatis masuk ke dashboard.")
    siapkan_form_input()
    pengaturan = muat_pengaturan()
    tarif = pengaturan["tarif"]

    riwayat = baca_input_petugas(tanpa_impor=True)   # hanya entri petugas; baris hasil impor Excel/CSV tidak dicampur ke daftar ini
    mentah = baca_input_petugas(lengkap=True, tanpa_impor=True)   # versi mentah masih memuat kolom Dicatat_Oleh
    n_impor = len(baca_input_petugas()) - len(riwayat)
    oleh_saya = int((mentah["Dicatat_Oleh"] == st.session_state["username"]).sum())
    baris_kpi([
        dict(ikon="🗂️", label="Entri tersimpan", nilai=angka_id(len(riwayat)), ket="dari semua petugas"),
        dict(ikon="🙋", label="Dicatat oleh Anda", nilai=angka_id(oleh_saya), ket=f"akun @{st.session_state['username']}"),
        dict(ikon="👥", label="Pengunjung dari entri petugas", nilai=f"{angka_id(riwayat['Jumlah_Pengunjung'].sum())} Orang",
             ket="ikut dihitung di dashboard"),
    ])
    if n_impor:
        st.caption(f"ℹ️ {angka_id(n_impor)} baris hasil impor Excel/CSV juga tersimpan (di {'database' if sambungan_db()[0] is not None else FILE_INPUT.name}) dan ikut dihitung di Analytics Dashboard, "
                   "tetapi tidak dicantumkan di daftar entri petugas.")
    mode, alasan = status_penyimpanan()
    if mode == "database":
        st.caption("🟢 Penyimpanan: database PostgreSQL (permanen).")
    elif alasan:
        st.warning(f"Database belum bisa dipakai, entri baru disimpan sementara di file CSV lokal. Penyebab: {alasan}")
    else:
        st.caption("📄 Penyimpanan: file CSV lokal. Isi DATABASE_URL di .streamlit/secrets.toml agar data tersimpan permanen.")
    if mode_data() == "simulasi":
        st.info("Mode Simulasi aktif: tombol Simpan hanya membuat struk contoh dan TIDAK menyimpan apa pun ke database desa. "
                "Matikan simulasi di sidebar untuk mencatat kunjungan sungguhan.")
    st.write("")

    # Tata letak loket (POS): formulir terstruktur di kiri, pratinjau transaksi atau bukti digital di kanan
    kiri, kanan = st.columns([1.35, 1], gap="large")
    with kiri:
        with st.container(border=True):
            st.markdown('<div class="judul-form"><span class="penanda-kartu"></span>Formulir kunjungan</div>', unsafe_allow_html=True)
            st.markdown('<div class="sub-form pertama"><b>1</b>Waktu &amp; Kategori</div>', unsafe_allow_html=True)
            c1, c2 = st.columns(2)
            c1.date_input("Tanggal kunjungan", max_value=hari_ini_wib(), key="in_tanggal")
            c2.selectbox("Kategori pengunjung", PILIHAN_KATEGORI, key="in_kategori", on_change=aksi_ubah_kategori,
                         help="Memilih kategori otomatis mengisi harga tiket sesuai tarif resmi desa.")
            st.markdown('<div class="sub-form"><b>2</b>Asal &amp; Saluran Promosi</div>', unsafe_allow_html=True)
            c3, c4 = st.columns(2)
            c3.selectbox("Asal kota", PILIHAN_KOTA, key="in_kota", on_change=aksi_ubah_kota)
            c4.selectbox("Saluran pemasaran", PILIHAN_SALURAN, key="in_saluran", help="Dari mana pengunjung mengetahui desa wisata ini?")
            st.markdown('<div class="sub-form"><b>3</b>Jumlah &amp; Tarif Tiket</div>', unsafe_allow_html=True)
            c5, c6 = st.columns(2)
            kategori = st.session_state["in_kategori"]
            resmi = tarif.get(kategori, 0)
            c5.number_input("Jumlah pengunjung (orang)", min_value=1, max_value=BATAS_JUMLAH, step=1, key="in_jumlah")
            c6.number_input("Harga tiket per orang (Rp)", min_value=0, max_value=BATAS_HARGA, step=1_000, key="in_harga",
                            help=f"Tarif resmi {kategori}: {rupiah(resmi)}. Terisi otomatis saat kategori dipilih; ubah hanya untuk harga khusus.")
            jumlah, harga = _angka_aman(st.session_state["in_jumlah"]), _angka_aman(st.session_state["in_harga"])
            if harga == resmi:
                st.caption(f"✅ Harga mengikuti tarif resmi {kategori} ({rupiah(resmi)}). Petugas cukup mengisi jumlah orang.")
            else:
                st.caption(f"⚠️ Harga berbeda dari tarif resmi {kategori} ({rupiah(resmi)}). Pastikan ini harga khusus atau potongan yang disetujui.")
            if not pengaturan["diatur"]:
                st.caption("ℹ️ Tarif masih nilai bawaan aplikasi. Admin Desa dapat menetapkan tarif resmi di Pengaturan > Tarif & Target.")
            with st.expander("Penilaian kepuasan dari petugas (opsional)"):
                st.selectbox("Tingkat kepuasan", ["Belum dinilai", 5, 4, 3, 2, 1], key="in_puas",
                             help="Disarankan dikosongkan. Biarkan pengunjung menilai sendiri lewat survei QR agar hasilnya objektif.")
            st.markdown(f"**Total pendapatan: {rupiah(jumlah * harga)}** &nbsp;·&nbsp; {angka_id(jumlah)} orang × {rupiah(harga)}")
            st.button("💾 Simpan Data Kunjungan", type="primary", key="simpan_input", on_click=aksi_simpan_input, **lebar_penuh())
            if st.session_state.get("galat_input"):
                st.error(st.session_state["galat_input"])
    with kanan:   # dirender setelah form, jadi pratinjau selalu membaca isian terbaru
        if st.session_state.get("struk"):
            tampil_struk(st.session_state["struk"])
        else:
            pratinjau_transaksi()

    st.write("")
    with st.expander("📋 Aturan pengisian agar data tetap bersih"):
        st.markdown(
            "- Pilih kategori, saluran, dan kota dari daftar. Jangan mengetik nama sendiri agar tidak terhitung sebagai kategori baru.\n"
            "- Harga tiket terisi otomatis dari tarif resmi saat kategori dipilih. Ubah hanya untuk harga khusus.\n"
            "- Kategori **Wisatawan Mancanegara** hanya berpasangan dengan kota **Mancanegara**; aplikasi menyesuaikannya otomatis.\n"
            "- Biarkan kepuasan *Belum dinilai*. Penilaian pengunjung diambil lewat survei QR di pintu keluar.\n"
            "- Satu baris mewakili satu rombongan atau satu kunjungan, bukan total sehari penuh.\n"
            "- Salah ketik? Minta Admin Desa mengoreksinya di bagian Kelola entri dengan menyebut nomor ID struk.")

    st.write("")
    st.subheader("Entri terbaru dari petugas")
    if riwayat.empty:
        st.info("Belum ada data yang diinput. Isi formulir di atas untuk mencatat kunjungan pertama.")
    else:
        terbaru = riwayat.iloc[::-1].head(10).copy()
        terbaru["Tanggal"] = terbaru["Tanggal"].dt.date
        st.caption(f"{angka_id(len(riwayat))} entri tersimpan. Menampilkan 10 terakhir.")
        tampil_tabel(rapikan_nama_kolom(terbaru), hide_index=True, column_config=konfigurasi_tabel_kunjungan())
    st.write("")
    bagian_kelola_entri()


# ---------- Menu 7: Pengaturan & Logout ----------
def aksi_hapus_input() -> None:
    """
    Callback tombol hapus: mengosongkan tabel kunjungan_petugas (bila database aktif), lalu menghapus file CSV dan
    cadangan sesi. Bila database sudah diatur tetapi tidak terjangkau, penghapusan dibatalkan agar tidak setengah terhapus.
    Callback boleh mereset kotak konfirmasi. Hanya peran Admin Desa yang boleh menghapus (diperiksa lagi di sini, bukan hanya di tombol).
    """
    if st.session_state.get("peran") != PERAN_ADMIN:
        st.session_state["konfirmasi_hapus"] = False
        st.session_state["galat_aksi"] = "Penghapusan dibatalkan: hanya akun Admin Desa yang dapat menghapus seluruh data input petugas."
        return
    mesin, alasan = sambungan_db()
    if mesin is None and alasan:
        st.session_state["konfirmasi_hapus"] = False
        st.session_state["galat_aksi"] = f"Penghapusan dibatalkan: database belum bisa dipakai ({alasan})."
        return
    if mesin is not None:
        try:
            with mesin.begin() as sambung:
                sambung.execute(sql_text(f"DELETE FROM {TABEL_PETUGAS}"))
            segarkan_cache_data()
        except Exception as galat:
            st.session_state["konfirmasi_hapus"] = False
            st.session_state["galat_aksi"] = f"Penghapusan dibatalkan, data di database tidak diubah. {_catat_gagal(galat)}"
            return
    try:
        FILE_INPUT.unlink()
    except OSError:   # file belum ada atau tidak bisa dihapus: tidak ada yang perlu dilakukan
        pass
    st.session_state.pop("input_cache", None)
    st.session_state["konfirmasi_hapus"] = False
    st.session_state["toast"] = "Seluruh data kunjungan (entri petugas dan hasil impor berkas) telah dihapus."
    catat_aktivitas("Menghapus seluruh data kunjungan")


def aksi_hapus_impor() -> None:
    """
    Callback tombol: menghapus semua baris dari SATU berkas impor (kolom Dicatat_Oleh sama persis), entri petugas tidak tersentuh.
    Hanya Admin Desa. Berkas bawaan proyek yang dihapus tidak diimpor ulang otomatis (penandanya tetap tersimpan).
    """
    sumber = st.session_state.get("hapus_impor_sumber")
    st.session_state["konfirmasi_hapus_impor"] = False
    if st.session_state.get("peran") != PERAN_ADMIN:
        st.session_state["galat_aksi"] = "Penghapusan dibatalkan: hanya akun Admin Desa yang dapat menghapus data impor."
        return
    if not sumber or not str(sumber).startswith(AWALAN_IMPOR):
        return
    mesin, _ = sambungan_db()
    n_db = 0
    if mesin is not None:
        try:
            with mesin.begin() as sambung:
                n_db = sambung.execute(sql_text(f'DELETE FROM {TABEL_PETUGAS} WHERE "Dicatat_Oleh" = :s'), {"s": sumber}).rowcount or 0
        except Exception as galat:  # noqa: BLE001
            st.session_state["galat_aksi"] = f"Penghapusan dibatalkan, data tidak diubah. {_catat_gagal(galat)}"
            return
        segarkan_cache_data()
    try:
        n_csv = _hapus_impor_csv(str(sumber))   # sisa di CSV lokal ikut dibersihkan agar tidak dikirim ulang ke database
    except (OSError, pd.errors.ParserError) as galat:
        st.session_state["galat_aksi"] = f"Data di file CSV lokal tidak bisa dihapus ({galat})."
        return
    n = n_db + n_csv
    nama = str(sumber)[len(AWALAN_IMPOR):]
    st.session_state["toast"] = f"{angka_id(n)} baris dari {nama} dihapus dari {'database' if mesin is not None else 'file CSV lokal'}."
    catat_aktivitas(f"Menghapus data impor {nama} ({n} baris)")


def aksi_kirim_csv() -> None:
    """
    Callback tombol 'Kirim sekarang': mengulang sinkron CSV lokal ke database tanpa menunggu jeda. Pengiriman biasanya sudah berjalan
    otomatis (sinkron_otomatis di main()); tombol ini untuk mencoba lagi setelah masalah database teratasi.
    """
    mesin, alasan = sambungan_db()
    if mesin is None:
        st.session_state["galat_aksi"] = "Tidak ada yang dikirim: database belum terhubung. " + alasan
        return
    pesan = sinkron_csv_lokal(paksa=True)
    galat = _status_db().get("sinkron_galat", "")
    if galat:
        st.session_state["galat_aksi"] = galat
    else:
        st.session_state["toast"] = " ".join(pesan) if pesan else "Tidak ada data CSV lokal yang perlu dikirim."


def bagian_riwayat_impor() -> None:
    """Tabel berkas Excel/CSV yang sudah tersimpan (di database, atau di CSV lokal bila database belum terhubung), dengan opsi hapus per berkas untuk Admin Desa."""
    mesin, _ = sambungan_db()
    try:
        riwayat = _riwayat_impor_dari_db(mesin) if mesin is not None else _riwayat_impor_lokal()
    except Exception as galat:  # noqa: BLE001
        if mesin is not None:
            _catat_gagal(galat)
        return
    tempat = "database" if mesin is not None else f"file {FILE_INPUT.name}"
    st.markdown("##### Riwayat impor berkas")
    if riwayat.empty:
        st.caption("Belum ada berkas yang diimpor. Unggah Excel atau CSV di Analytics Dashboard, atau taruh berkasnya di folder data_masuk/. "
                   f"Datanya otomatis tersimpan permanen di {tempat}.")
        return
    tabel = pd.DataFrame({
        "Berkas": riwayat["Sumber"].astype(str).str.removeprefix(AWALAN_IMPOR),
        "Baris": riwayat["Baris"].astype(int),
        "Pengunjung": riwayat["Pengunjung"].astype(int),
        "Data dari": [tgl_id(pd.Timestamp(v)) for v in riwayat["Dari"]],
        "Data sampai": [tgl_id(pd.Timestamp(v)) for v in riwayat["Sampai"]],
        "Diimpor (WIB)": pd.to_datetime(riwayat["Diimpor"], errors="coerce").dt.strftime("%d-%m-%Y %H:%M"),
    })
    tampil_tabel(tabel, hide_index=True)
    st.caption("Berkas dengan nama sama yang diunggah lagi hanya menambah baris yang belum ada. Berkas di folder "
               "data_masuk/ diimpor otomatis sekali per isi berkas.")
    if st.session_state.get("peran") == PERAN_ADMIN:
        with st.expander("🗑️ Hapus data satu berkas impor"):
            st.selectbox("Pilih berkas", riwayat["Sumber"].tolist(), key="hapus_impor_sumber",
                         format_func=lambda nilai: str(nilai)[len(AWALAN_IMPOR):])
            st.caption("Hanya baris dari berkas ini yang dihapus; entri petugas dan berkas lain tidak tersentuh. "
                       "Berkas bawaan proyek yang dihapus tidak diimpor ulang otomatis. Unggah manual bila ingin memasukkannya lagi.")
            st.checkbox(f"Saya paham, hapus data berkas ini dari {tempat}", key="konfirmasi_hapus_impor")
            st.button("Hapus data berkas ini", on_click=aksi_hapus_impor, disabled=not st.session_state.get("konfirmasi_hapus_impor", False))


def buat_template_excel() -> bytes:
    """
    Template Excel kosong: hanya header kolom wajib (tanpa baris contoh, supaya tidak ada data palsu yang ikut terunggah).
    Kolom kategori dan saluran punya daftar pilihan; petunjuk format ada di catatan pada tiap header.
    """
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation

    kosong = pd.DataFrame(columns=KOLOM_WAJIB)
    penyangga = io.BytesIO()
    with pd.ExcelWriter(penyangga, engine="openpyxl") as penulis:
        tulis_sheet(penulis, kosong, "Data")
        ws = penulis.sheets["Data"]
        petunjuk = {
            "Tanggal": "Tanggal kunjungan, format TTTT-BB-HH, misalnya 2026-01-15.",
            "Kategori_Pengunjung": "Pilih dari daftar.",
            "Saluran_Pemasaran": "Pilih dari daftar: dari mana pengunjung tahu tentang desa.",
            "Asal_Kota": "Nama kota/kabupaten asal, misalnya Surabaya. Tulis 'Mancanegara' untuk wisatawan asing.",
            "Jumlah_Pengunjung": "Bilangan bulat lebih dari 0.",
            "Harga_Tiket_Per_Orang": "Rupiah per orang, tanpa titik atau 'Rp', misalnya 15000.",
            "Total_Pendapatan": "Jumlah x harga. Boleh dikosongkan, aplikasi menghitungnya.",
            "Tingkat_Kepuasan": "Angka 1 sampai 5. Boleh dikosongkan bila tidak ada.",
        }
        for i, nama in enumerate(KOLOM_WAJIB, start=1):
            ws.cell(row=1, column=i).comment = Comment(petunjuk[nama], "Sistem Informasi Desa Wisata")
            ws.column_dimensions[get_column_letter(i)].width = max(len(nama) + 4, 16)
        # Daftar pilihan langsung di dalam validasi (batas 255 karakter, cukup untuk kategori dan saluran). Kota terlalu panjang untuk itu dan
        # tidak diberi sheet bantu tersembunyi, karena sheet bantu akan ikut terbaca (dan dilaporkan "dilewati") saat berkas diunggah.
        for nama, daftar in {"Kategori_Pengunjung": PILIHAN_KATEGORI, "Saluran_Pemasaran": PILIHAN_SALURAN}.items():
            huruf = get_column_letter(KOLOM_WAJIB.index(nama) + 1)
            validasi = DataValidation(type="list", formula1='"' + ",".join(daftar) + '"', allow_blank=True, showErrorMessage=True,
                                      errorTitle="Pilihan tidak dikenal", error="Pilih salah satu dari daftar.")
            ws.add_data_validation(validasi)
            validasi.add(f"{huruf}2:{huruf}5000")
    return penyangga.getvalue()


PERTANYAAN_UMUM = [
    ("Dari mana data pada dashboard berasal?",
     "Data asli desa disimpan di database: entri dari form Input Data, ditambah semua berkas Excel/CSV yang diunggah atau ditaruh di folder "
     "data_masuk. Tanpa database, semuanya tersimpan di file lokal data_input_petugas.csv dan dikirim otomatis ke database begitu terhubung."),
    ("Bagaimana memakai data nyata desa?",
     "Siapkan Excel atau CSV dengan kolom yang sama seperti template (unduh di tab Kelola Data), lalu unggah lewat panel Sumber Data & Filter "
     "di Analytics Dashboard, atau taruh berkasnya di folder data_masuk. Datanya otomatis tersimpan permanen, di database bila terhubung atau di "
     "file lokal bila belum (mengunggah berkas yang sama dua kali tidak menggandakan data), dan semua menu langsung memakainya. Cek menu EDA > Kualitas Data "
     "untuk memastikan tidak ada baris yang melanggar aturan."),
    ("Apakah rekomendasi ini bukti sebab-akibat?",
     "Bukan. Saran dihitung ulang dari data aktif dan hanya menunjukkan pola (korelasi). Jadikan bahan diskusi dengan pengelola, "
     "lalu uji dengan kampanye kecil sebelum memindahkan anggaran besar."),
    ("Apakah data input petugas aman?",
     "Bila DATABASE_URL sudah diatur di .streamlit/secrets.toml, data tersimpan permanen di tabel kunjungan_petugas pada PostgreSQL (Supabase) "
     "dan tetap ada walau aplikasi restart. Bila belum diatur atau database sedang tidak terjangkau, data disimpan di file data_input_petugas.csv "
     "di samping app.py; file ini bisa hilang di hosting gratis, jadi unduh cadangannya di tab Kelola Data. Begitu database terhubung, isi CSV lokal dikirim otomatis."),
]


def tab_tarif_target() -> None:
    """Tarif tiket resmi per kategori, target pendapatan bulanan, dan alamat aplikasi. Hanya Admin Desa yang boleh menyimpan."""
    pengaturan = muat_pengaturan()
    admin = st.session_state.get("peran") == PERAN_ADMIN
    st.caption("Tarif menjadi harga otomatis di form Input Data. Target bulanan memunculkan progress bar dan proyeksi di Beranda dan Dashboard. "
               "Alamat aplikasi dan tautan Google Form dipakai untuk membuat QR Code survei kepuasan.")
    if not pengaturan["diatur"]:
        st.warning("Belum ada pengaturan yang disimpan. Tarif memakai nilai bawaan aplikasi (hanya contoh, bukan tarif resmi) dan target bulanan belum "
                   "ditetapkan. Isi sesuai keputusan desa.")
    if not admin:
        st.info("Hanya **Admin Desa** yang dapat mengubah pengaturan ini. Nilai yang berlaku saat ini:")
        tampil_tabel(pd.DataFrame({"Kategori": list(pengaturan["tarif"]), "Tarif per orang": [rupiah(v) for v in pengaturan["tarif"].values()]}),
                     hide_index=True)
        st.write(f"Target pendapatan bulanan: **{rupiah(pengaturan['target_bulanan']) if pengaturan['target_bulanan'] else 'belum ditetapkan'}**")
        st.write(f"Tautan Google Form review: **{pengaturan['url_google_form'] or 'belum diisi'}**")
        return
    with st.form("form_tarif"):
        st.markdown("##### Tarif tiket resmi (Rp per orang)")
        kolom = st.columns(2)
        tarif = {}
        for i, kategori in enumerate(PILIHAN_KATEGORI):
            tarif[kategori] = kolom[i % 2].number_input(kategori, min_value=0, max_value=BATAS_HARGA, step=1000,
                                                       value=int(pengaturan["tarif"][kategori]), key=f"tarif_{i}")
        st.markdown("##### Target, alamat aplikasi, dan Google Form")
        target = st.number_input("Target pendapatan bulanan (Rp)", min_value=0, step=500_000, value=int(pengaturan["target_bulanan"]),
                                 help="Isi 0 bila belum ada target. Progress bar baru tampil setelah target diisi.")
        url = st.text_input("Alamat aplikasi (URL)", value=pengaturan["url_aplikasi"], placeholder="https://nama-aplikasi.streamlit.app",
                            help="Alamat publik setelah di-deploy. Dipakai untuk QR Code survei.")
        url_form = st.text_input("Tautan Google Form review", value=pengaturan["url_google_form"], placeholder="https://forms.gle/...",
                                 help="Tersimpan permanen dan menjadi isian awal pembuat QR Code (opsi Google Form Review). Tautan dipakai apa adanya. Kosongkan bila tidak dipakai.")
        simpan = st.form_submit_button("💾 Simpan pengaturan", type="primary")
    if simpan:
        url, url_form = url.strip(), url_form.strip()
        galat_input = []
        if url and tautan_survei(url) is None:
            galat_input.append("Alamat aplikasi harus berupa alamat web, misalnya https://nama-aplikasi.streamlit.app")
        if url_form and tautan_google_form(url_form) is None:
            galat_input.append("Tautan Google Form harus diawali http:// atau https://, tanpa spasi atau tanda kutip, "
                               "misalnya https://forms.gle/xxxxxxxx")
        if galat_input:
            for pesan_galat in galat_input:
                st.error(pesan_galat)
        else:
            berhasil, pesan = simpan_pengaturan(tarif, int(target), url, st.session_state["username"], url_form)
            if berhasil:
                catat_aktivitas("Mengubah tarif dan target bulanan")
                st.session_state["toast"] = pesan
                st.rerun()
            else:
                st.error(pesan)
    st.caption("Mengubah tarif hanya memengaruhi entri baru. Entri lama tidak berubah; koreksi satuan lewat Input Data > Kelola entri.")


def tab_akun() -> None:
    """Pengelolaan akun login oleh Admin Desa: tambah, ganti kata sandi, nonaktifkan atau aktifkan kembali."""
    if st.session_state.get("peran") != PERAN_ADMIN:
        st.info("Pengelolaan akun hanya untuk Admin Desa.")
        return
    mode = _mode_akun()
    me = st.session_state["username"]
    if mode == "putus":
        st.warning("Database belum terjangkau, jadi akun belum bisa diubah. Daftar di bawah hanya memuat akun dari Secrets.")
    semua = semua_akun()
    st.markdown("##### Daftar akun")
    tampil_tabel(pd.DataFrame([{"Username": u, "Nama": a["nama"], "Peran": a["peran"], "Status": "Aktif" if a.get("aktif", True) else "Nonaktif",
                                "Disimpan di": a["sumber"]} for u, a in sorted(semua.items())]), hide_index=True)
    st.caption("Hanya hash kata sandi yang tersimpan. Admin tidak bisa melihat kata sandi siapa pun. Akun dari Secrets bisa diubah di sini; "
               "perubahannya tersimpan di database dan menggantikan Secrets.")
    if mode == "putus":
        return
    admin_aktif = [u for u, a in semua.items() if a.get("aktif", True) and a["peran"] == PERAN_ADMIN]

    st.markdown("##### Tambah akun")
    with st.form("form_akun_baru", clear_on_submit=True):
        k1, k2 = st.columns(2)
        username = k1.text_input("Username", placeholder="huruf kecil, tanpa spasi")
        nama = k2.text_input("Nama tampilan")
        peran = k1.selectbox("Peran", PILIHAN_PERAN, help="Admin Desa: hak penuh. Petugas Loket: melihat semua menu dan menginput data.")
        sandi = k2.text_input("Kata sandi", type="password", placeholder=f"minimal {MIN_SANDI} karakter")
        ulang = k2.text_input("Ulangi kata sandi", type="password")
        tambah = st.form_submit_button("Tambah akun", type="primary")
    if tambah:
        uname = username.strip().lower()
        galat = validasi_akun_baru(uname, sandi, ulang)
        if not galat and uname in semua:
            galat = "Username itu sudah dipakai. Pilih yang lain."
        if galat:
            st.error(galat)
        else:
            ok, pesan = simpan_akun(uname, nama.strip() or uname.title(), peran, hash_sandi(sandi), True, me)
            if ok:
                catat_aktivitas(f"Menambah akun {uname}")
                st.session_state["toast"] = f"Akun {uname} ditambahkan."
                st.rerun()
            st.error(pesan)

    if not semua:
        st.caption("Belum ada akun tersimpan untuk diubah.")
        return
    st.markdown("##### Ubah akun")
    pilih = st.selectbox("Pilih akun", sorted(semua), key="akun_dipilih")
    a = semua[pilih]
    kiri, kanan = st.columns(2)
    with kiri.form("form_akun_sandi", clear_on_submit=True):
        baru = st.text_input("Kata sandi baru", type="password", placeholder=f"minimal {MIN_SANDI} karakter")
        ulang_baru = st.text_input("Ulangi kata sandi baru", type="password")
        ganti = st.form_submit_button("Ganti kata sandi")
    if ganti:
        galat = validasi_akun_baru(pilih, baru, ulang_baru)
        if galat:
            st.error(galat)
        else:
            ok, pesan = simpan_akun(pilih, a["nama"], a["peran"], hash_sandi(baru), a.get("aktif", True), me)
            if ok:
                catat_aktivitas(f"Mengganti kata sandi {pilih}")
                st.session_state["toast"] = f"Kata sandi {pilih} diganti."
                st.rerun()
            st.error(pesan)
    with kanan:
        aktif = a.get("aktif", True)
        st.markdown(f"Status akun **{pilih}**: {'Aktif' if aktif else 'Nonaktif'}")
        terakhir_admin = aktif and a["peran"] == PERAN_ADMIN and len(admin_aktif) <= 1
        if aktif and pilih == me:
            st.caption("Akun yang sedang Anda pakai tidak bisa dinonaktifkan.")
        elif terakhir_admin:
            st.caption("Ini satu-satunya Admin Desa aktif, jadi tidak bisa dinonaktifkan.")
        elif st.button("Nonaktifkan akun" if aktif else "Aktifkan kembali", key=f"toggle_{pilih}"):
            ok, pesan = simpan_akun(pilih, a["nama"], a["peran"], a["sandi_hash"] or hash_sandi(a["sandi"]), not aktif, me)
            if ok:
                catat_aktivitas(("Menonaktifkan" if aktif else "Mengaktifkan") + f" akun {pilih}")
                st.session_state["toast"] = f"Akun {pilih} " + ("dinonaktifkan." if aktif else "diaktifkan kembali.")
                st.rerun()
            st.error(pesan)


def halaman_pengaturan() -> None:
    banner("Akun & sistem", "Pengaturan & Logout", "Profil dan sesi aktif Anda, pengelolaan data, informasi aplikasi, serta tombol keluar.")
    mulai: datetime = st.session_state["login_waktu"]
    menit = int((sekarang_wib() - mulai).total_seconds() // 60)
    _, sumber, _ = data_dasar()
    tab_profil, tab_tarif, tab_data, tab_akun_ui, tab_tentang = st.tabs(["👤 Profil & Sesi", "🎯 Tarif & Target", "🗂️ Kelola Data", "👥 Akun", "ℹ️ Tentang Aplikasi"])

    # ---- Tab 1: profil, status sesi, riwayat aktivitas, dan logout ----
    with tab_profil:
        kiri, kanan = st.columns([2, 3])
        with kiri:
            st.markdown(html_rapat(f"""<div class="profil"><div class="avatar">{escape(inisial(st.session_state['nama']))}</div>
                <div><b>{escape(st.session_state['nama'])}</b><span>{escape(st.session_state['peran'])} · @{escape(st.session_state['username'])}</span></div></div>"""),
                        unsafe_allow_html=True)
            st.success("Sesi aktif. Anda masuk sebagai " + st.session_state["peran"] + ".")
            st.caption(f"Sesi berakhir otomatis bila tidak ada aktivitas selama {DURASI_IDLE_MENIT} menit.")
        with kanan:
            info = pd.DataFrame({
                "Keterangan": ["Nama pengguna", "Username", "Peran", "Masuk sejak", "Lama sesi", "Sumber data aktif", "Entri input petugas"],
                "Nilai": [st.session_state["nama"], st.session_state["username"], st.session_state["peran"],
                          mulai.strftime("%d %b %Y, %H:%M:%S"), f"{menit} menit", sumber, f"{angka_id(len(baca_input_petugas()))} entri"],
            })
            tampil_tabel(info, hide_index=True)

        st.markdown("##### Riwayat aktivitas sesi ini")
        log = st.session_state.get("log_aktivitas", [])
        if log:
            tampil_tabel(pd.DataFrame(log[::-1]), hide_index=True, height=min(36 * len(log) + 40, 340))
        else:
            st.caption("Belum ada aktivitas tercatat.")

        st.markdown("##### Keluar")
        st.caption("Keluar menghapus seluruh data sesi, termasuk file yang diunggah pada dashboard.")
        if st.button("🚪 Log Out (Keluar)", type="primary"):
            logout()

    # ---- Tab Tarif & Target ----
    with tab_tarif:
        tab_tarif_target()

    # ---- Tab Akun ----
    with tab_akun_ui:
        tab_akun()

    # ---- Tab 2: kelola data ----
    with tab_data:
        petugas = baca_input_petugas()
        n_impor = len(petugas) - len(baca_input_petugas(tanpa_impor=True))
        mode, alasan = status_penyimpanan()
        if mode == "database":
            ket_data = f"{angka_id(len(petugas) - n_impor)} dari form petugas, {angka_id(n_impor)} dari impor berkas"
        else:
            ket_data = f"{angka_id(len(petugas) - n_impor)} dari form petugas, {angka_id(n_impor)} dari impor berkas (di {FILE_INPUT.name})"
        baris_kpi([
            dict(ikon="📦", label="Sumber data aktif", nilai=sumber.split(":")[0], ket=sumber, kecil=True),
            dict(ikon="🗂️", label="Data kunjungan tersimpan", nilai=angka_id(len(petugas)), ket=ket_data),
            dict(ikon="📐", label="Kolom wajib", nilai=str(len(KOLOM_WAJIB)), ket="lihat template di bawah"),
        ])
        st.write("")
        if st.session_state.get("galat_aksi"):
            st.error(st.session_state.pop("galat_aksi"))
        if mode == "database":
            st.success("Terhubung ke database PostgreSQL. Entri dari form, unggahan Excel/CSV, dan berkas bawaan proyek tersimpan permanen "
                       "di tabel kunjungan_petugas.")
            if FILE_INPUT.exists() or FILE_SURVEI.exists():
                st.info("Ada data di file CSV lokal (tersimpan saat database belum diatur atau terputus). Aplikasi mengirimnya otomatis ke database; "
                        "tombol di bawah mengulang pengiriman tanpa menunggu.")
                if _status_db().get("sinkron_galat"):
                    st.warning(f"Pengiriman otomatis tertunda: {_status_db()['sinkron_galat']}")
                st.button("🔄 Kirim sekarang", on_click=aksi_kirim_csv)
            for nama_berkas, galat_berkas in _status_db().get("impor_galat", {}).items():
                st.warning(f"Impor otomatis {nama_berkas} belum berjalan: {galat_berkas}")
            bagian_riwayat_impor()
        elif alasan:
            st.warning(f"Database belum bisa dipakai, memakai file CSV lokal sementara. Penyebab: {alasan}")
        else:
            st.info(f"Database belum diatur. Entri petugas, unggahan Excel/CSV, dan berkas bawaan proyek tetap tersimpan permanen di file lokal {FILE_INPUT.name} "
                    "(di samping app.py), jadi tidak hilang saat refresh atau restart. Isi DATABASE_URL di .streamlit/secrets.toml (contohnya di "
                    "secrets.toml.example) lalu jalankan ulang aplikasi: isi CSV itu dikirim otomatis ke database tanpa data ganda. Di hosting gratis "
                    "file lokal bisa hilang saat server restart, jadi pakai database untuk penyimpanan yang benar-benar permanen.")
        if mode != "database":
            for nama_berkas, galat_berkas in _status_db().get("impor_galat", {}).items():
                st.warning(f"Impor otomatis {nama_berkas} belum berjalan: {galat_berkas}")
            bagian_riwayat_impor()
        st.write("")
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("##### Template data desa")
            st.caption("Berisi header kolom wajib dan satu baris contoh. Isi dengan data nyata lalu unggah di Analytics Dashboard; datanya otomatis tersimpan permanen (database bila terhubung, file lokal bila belum).")
            st.download_button("⬇️ Unduh template Excel", buat_template_excel(), "template_data_desa_wisata.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with c2:
            st.markdown("##### Cadangan data input petugas")
            if petugas.empty:
                st.caption("Belum ada data input petugas untuk dicadangkan.")
            else:
                ekspor = petugas.copy()
                ekspor["Tanggal"] = ekspor["Tanggal"].dt.strftime("%Y-%m-%d")
                st.caption("Simpan cadangan secara berkala, terutama bila aplikasi berjalan di hosting gratis.")
                st.download_button("⬇️ Unduh data input petugas (CSV)", ekspor.to_csv(index=False).encode("utf-8-sig"),
                                   "data_input_petugas.csv", mime="text/csv")
        st.markdown("##### Zona hati-hati")
        if petugas.empty:
            st.caption("Tidak ada data input petugas yang bisa dihapus.")
        elif st.session_state.get("peran") != PERAN_ADMIN:
            st.caption("Hanya akun Admin Desa yang dapat menghapus seluruh data input petugas.")
        else:
            st.warning("Menghapus seluruh data kunjungan di database (entri petugas DAN hasil impor Excel/CSV) bersifat permanen dan tidak bisa dibatalkan. "
                       "Berkas bawaan proyek tidak diimpor ulang otomatis setelahnya.")
            st.checkbox("Saya paham, hapus seluruh data kunjungan (entri petugas dan hasil impor)", key="konfirmasi_hapus")
            st.button("🗑️ Hapus seluruh data kunjungan", on_click=aksi_hapus_input,
                      disabled=not st.session_state.get("konfirmasi_hapus", False))

    # ---- Tab 3: tentang aplikasi ----
    with tab_tentang:
        st.markdown(html_rapat(f"""<div class="kartu"><h4>Sistem Informasi &amp; Analytics Desa Wisata, versi {VERSI_APLIKASI}</h4>
            <p>Aplikasi analitik untuk Desa Wisata Kampung Majapahit Bejijong. Mitra: LP3SDM Sanggar Bhagaskara.
            Proyek MSIB, D4 Manajemen Informatika, Universitas Negeri Surabaya.</p></div>"""), unsafe_allow_html=True)
        st.write("")
        with st.expander("📱 Pasang di ponsel (layar utama atau APK)"):
            if di_dalam_apk():
                st.success("Anda sedang memakai aplikasi Android. Pembaruan aplikasi web otomatis tampil di sini tanpa memasang APK baru.")
            st.markdown(
                "**Tanpa APK:** buka alamat aplikasi di Chrome Android, ketuk menu titik tiga, lalu pilih *Instal aplikasi* atau *Tambahkan ke layar utama*. "
                "Di iPhone: Safari, tombol Bagikan, *Tambahkan ke Layar Utama*.\n\n"
                "**Sebagai APK:** proyek Android ada di folder `android/` repositori. Di GitHub: *Actions > Bangun APK Android > Run workflow*, "
                "isi alamat aplikasi, lalu unduh berkas APK dari hasilnya. Langkah lengkap ada di `android/README.md`. "
                "APK hanyalah pembungkus: isinya tetap aplikasi web ini, jadi tetap membutuhkan internet."
            )
        st.markdown("##### Teknologi")
        st.markdown("".join(f'<span class="tag">{t}</span>' for t in
                            ["Python", "Streamlit", "Pandas", "NumPy", "Plotly", "OpenPyXL", "SQLAlchemy", "PostgreSQL"]), unsafe_allow_html=True)
        with st.expander("🧰 Pemeriksa pustaka (buka bila QR, PDF, atau database tidak muncul)"):
            daftar = status_pustaka()
            tampil_tabel(pd.DataFrame(daftar), hide_index=True)
            st.caption(f"Python: {sys.executable} (versi {sys.version.split()[0]}) · Streamlit {st.__version__} · Pandas {pd.__version__}")
            kurang = [d["Pustaka"] for d in daftar if d["Status"].startswith("❌") and d["Pustaka"] != "xlrd"]
            if kurang:
                st.warning("Ada pustaka yang belum terpasang. Jalankan di Command Prompt, lalu mulai ulang Streamlit:")
                st.code(perintah_pasang(kurang), language="bash")
            else:
                st.success("Semua pustaka utama terpasang di Python ini.")
        st.markdown("##### Alur kerja CRISP-DM")
        tampil_crisp(list(range(len(FASE_CRISP))))
        st.markdown("##### Pertanyaan umum")
        for tanya, jawab in PERTANYAAN_UMUM:
            with st.expander(tanya):
                st.write(jawab)
        st.caption("Data contoh adalah simulasi. Rekomendasi baru bermakna setelah dipakai dengan data nyata mitra.")


# ============================================================================
# 7. MAIN: ROUTER HALAMAN
# ============================================================================
def main() -> None:
    st.session_state.setdefault("logged_in", False)   # status login awal
    st.markdown(CSS_UMUM, unsafe_allow_html=True)
    pasang_pwa()

    if _param_survei():   # QR di pintu keluar: formulir survei publik, TANPA login dan tanpa akses ke menu lain
        halaman_survei_publik()
        return
    if not sudah_login():
        halaman_login()
        return
    if periksa_idle():   # sesi ditutup otomatis setelah lama tidak aktif
        halaman_login()
        return
    ada = daftar_akun()
    if ada:   # akun dinonaktifkan atau diubah admin: berlaku pada interaksi berikutnya, tanpa menunggu sesi berakhir
        akun_kini = ada.get(st.session_state.get("username", ""))
        if akun_kini is None:
            st.session_state.clear()
            st.session_state["logged_in"] = False
            st.session_state["pesan_login"] = ("peringatan", "Akun Anda sudah dinonaktifkan atau dihapus oleh Admin Desa.")
            halaman_login()
            return
        st.session_state["peran"] = akun_kini["peran"]

    if not simulasi_tersedia():   # fitur dimatikan: pastikan tidak ada sisa status simulasi
        st.session_state["mode_simulasi"] = False
    if not st.session_state.get("mode_simulasi"):   # mode simulasi tidak menyentuh data asli
        sinkron_otomatis()   # berkas bawaan proyek dan CSV lokal masuk ke database otomatis (permanen, tanpa data ganda)
    pesan = st.session_state.pop("toast", None)   # pemberitahuan singkat yang diminta sebelum st.rerun()
    if pesan:
        st.toast(pesan, icon="✅")

    menu = sidebar_navigasi()
    if st.session_state.get("menu_terakhir") != menu:
        st.session_state["menu_terakhir"] = menu
        catat_aktivitas(f"Membuka menu {menu}")
    peta_halaman = {
        MENU["beranda"]: halaman_beranda,
        MENU["dashboard"]: halaman_dashboard,
        MENU["eda"]: halaman_eda,
        MENU["rekomendasi"]: halaman_rekomendasi,
        MENU["laporan"]: halaman_laporan,
        MENU["input"]: halaman_input,
        MENU["pengaturan"]: halaman_pengaturan,
    }
    if st.session_state.get("mode_simulasi"):
        st.markdown('<div class="mode-simulasi">🎭 <b>MODE SIMULASI PRESENTASI</b>: seluruh angka di halaman ini adalah '
                    'data contoh, bukan data asli desa. Jangan dipakai sebagai laporan resmi.</div>', unsafe_allow_html=True)
    if menu in (MENU["beranda"], MENU["eda"], MENU["rekomendasi"], MENU["laporan"]) and tanpa_data():
        banner("Data belum tersedia", menu.split(" ", 1)[1], "Halaman ini terisi otomatis begitu ada data kunjungan asli.")
        halaman_data_kosong()
    else:
        peta_halaman[menu]()
    navigasi_antar_menu(menu)   # tombol pindah menu di bagian bawah SETIAP halaman
    footer_app()


main()
