"""
dokumen.py: pembuat berkas untuk aplikasi Desa Wisata Kampung Majapahit Bejijong.

Isi modul ini:
  - qr_png()            : kode QR (PNG) dari teks atau alamat web
  - buat_struk_png()    : struk / bukti kunjungan digital (PNG) untuk rombongan
  - buat_poster_qr_png(): poster QR survei kepuasan untuk dicetak dan ditempel di pintu keluar
  - buat_laporan_pdf()  : rekap bulanan siap cetak (PDF A4) untuk Kepala Desa atau Dinas Pariwisata

Pustaka yang dibutuhkan: segno (QR), Pillow (gambar, sudah ikut terpasang bersama Streamlit), dan fpdf2 (PDF).
Bila salah satu belum terpasang, fungsi terkait tidak tersedia (lihat ADA_QR, ADA_GAMBAR, ADA_PDF) dan aplikasi
menyembunyikan tombolnya, bukan error. Modul ini tidak mengimpor Streamlit sehingga mudah diuji sendiri.
"""
from __future__ import annotations

import io

try:
    import segno
    ADA_QR = True
except ImportError:
    segno = None
    ADA_QR = False
try:
    from PIL import Image, ImageDraw, ImageFont
    ADA_GAMBAR = True
except ImportError:
    Image = ImageDraw = ImageFont = None
    ADA_GAMBAR = False
try:
    from fpdf import FPDF
    ADA_PDF = True
except ImportError:
    FPDF = None
    ADA_PDF = False

# Palet Majapahit (sama dengan app.py)
TERAKOTA = (139, 58, 43)
EMAS = (212, 175, 55)
KAYU = (110, 71, 59)
COKELAT_TUA = (59, 38, 32)
KREM = (250, 248, 245)
KREM_TUA = (247, 235, 221)
GARIS = (232, 223, 214)
TEKS = (43, 31, 26)
ABU = (107, 90, 80)

NAMA_DESA = "Desa Wisata Kampung Majapahit Bejijong"


# ============================================================================
# Kode QR
# ============================================================================
def qr_png(teks: str, skala: int = 8, border: int = 2) -> bytes | None:
    """PNG kode QR untuk `teks` (hitam kecokelatan di atas putih agar mudah dipindai). None bila segno belum terpasang."""
    if not ADA_QR or not teks:
        return None
    penyangga = io.BytesIO()
    segno.make(teks, error="m").save(penyangga, kind="png", scale=skala, border=border, dark="#3B2620", light="#FFFFFF")
    return penyangga.getvalue()


# ============================================================================
# Gambar (struk dan poster)
# ============================================================================
_DAFTAR_FONT = {
    False: ["DejaVuSans.ttf", "LiberationSans-Regular.ttf", "Arial.ttf", "arial.ttf", "Helvetica.ttc"],
    True: ["DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf", "Arial Bold.ttf", "arialbd.ttf", "Arial.ttf"],
}


def _font(ukuran: int, tebal: bool = False):
    """Font TrueType dari sistem; bila tidak ada, font bawaan Pillow (mendukung ukuran sejak Pillow 10.1)."""
    for nama in _DAFTAR_FONT[tebal]:
        try:
            return ImageFont.truetype(nama, ukuran)
        except OSError:
            continue
    try:
        return ImageFont.load_default(size=ukuran)
    except TypeError:   # Pillow lama: tidak bisa mengatur ukuran
        return ImageFont.load_default()


def _lebar(gambar_draw, teks: str, font) -> int:
    kotak = gambar_draw.textbbox((0, 0), teks, font=font)
    return kotak[2] - kotak[0]


def _bungkus(gambar_draw, teks: str, font, lebar_maks: int) -> list[str]:
    """Memecah teks panjang menjadi beberapa baris sesuai lebar piksel."""
    baris, sekarang = [], ""
    for kata in str(teks).split():
        coba = f"{sekarang} {kata}".strip()
        if _lebar(gambar_draw, coba, font) <= lebar_maks or not sekarang:
            sekarang = coba
        else:
            baris.append(sekarang)
            sekarang = kata
    if sekarang:
        baris.append(sekarang)
    return baris or [""]


def _png(gambar) -> bytes:
    penyangga = io.BytesIO()
    gambar.save(penyangga, format="PNG", optimize=True)
    return penyangga.getvalue()


def _tempel_qr(gambar, teks_qr: str, kiri: int, atas: int, sisi: int) -> bool:
    """Menempel kode QR berukuran `sisi` piksel. False bila QR tidak tersedia."""
    data = qr_png(teks_qr, skala=10, border=1)
    if data is None:
        return False
    qr = Image.open(io.BytesIO(data)).convert("RGB").resize((sisi, sisi), Image.NEAREST)
    gambar.paste(qr, (kiri, atas))
    return True


def buat_struk_png(struk: dict, teks_qr: str = "") -> bytes | None:
    """
    Struk / bukti kunjungan digital (PNG, lebar 720 px). `struk` berisi: nomor (teks, mis. 'ID #00042'), tanggal, kategori,
    saluran, kota, jumlah, harga, total, petugas, waktu, aman (bool). Kode QR memuat `teks_qr` (kode referensi kunjungan).
    """
    if not ADA_GAMBAR:
        return None
    lebar = 720
    baris_info = [("Tanggal kunjungan", struk["tanggal"]), ("Kategori", struk["kategori"]), ("Saluran", struk["saluran"]),
                  ("Asal kota", struk["kota"]), ("Jumlah pengunjung", f"{struk['jumlah']} orang"),
                  ("Harga tiket", struk["harga_teks"]), ("Dicatat oleh", struk["petugas"]), ("Waktu catat", struk["waktu"])]
    tinggi = 160 + 92 + len(baris_info) * 44 + 8 + 130 + 170 + 24 + 60   # kanvas selalu lebih tinggi dari isi, lalu dipotong di akhir
    gambar = Image.new("RGB", (lebar, tinggi), "white")
    pena = ImageDraw.Draw(gambar)

    # kepala: pita terakota + garis emas
    pena.rectangle([0, 0, lebar, 112], fill=TERAKOTA)
    pena.rectangle([0, 112, lebar, 120], fill=EMAS)
    pena.text((36, 22), "BUKTI KUNJUNGAN", font=_font(34, True), fill="white")
    pena.text((36, 70), NAMA_DESA, font=_font(20), fill=(241, 222, 208))

    # nomor transaksi
    y = 150
    pena.text((36, y), struk["nomor"], font=_font(46, True), fill=TERAKOTA)
    if struk.get("aman") is False:
        pena.text((36, y + 58), "Belum tersimpan permanen di database", font=_font(18), fill=(160, 90, 20))
    y += 92

    for label, isi in baris_info:
        pena.line([(36, y - 6), (lebar - 36, y - 6)], fill=GARIS, width=2)
        pena.text((36, y + 4), label, font=_font(20), fill=ABU)
        font_isi = _font(22, True)
        teks = str(isi)
        while _lebar(pena, teks, font_isi) > lebar - 280 - 36 and len(teks) > 4:
            teks = teks[:-2]
        pena.text((280, y + 2), teks if teks == str(isi) else teks + "…", font=font_isi, fill=TEKS)
        y += 44

    # total
    y += 8
    pena.rounded_rectangle([36, y, lebar - 36, y + 100], radius=16, fill=KREM_TUA, outline=EMAS, width=3)
    pena.text((60, y + 16), "TOTAL PEMBAYARAN", font=_font(18, True), fill=KAYU)
    pena.text((60, y + 42), struk["total_teks"], font=_font(40, True), fill=TERAKOTA)
    y += 130

    # QR dan catatan
    sisi = 170
    ada_qr = bool(teks_qr) and _tempel_qr(gambar, teks_qr, 36, y, sisi)
    kiri_teks = 36 + sisi + 24 if ada_qr else 36
    catatan = ("Kode QR berisi kode referensi kunjungan ini. Simpan atau tunjukkan struk ini bila ada koreksi data."
               if ada_qr else "Simpan struk ini sebagai bukti kunjungan.")
    for i, baris in enumerate(_bungkus(pena, catatan, _font(18), lebar - kiri_teks - 36)):
        pena.text((kiri_teks, y + 10 + i * 26), baris, font=_font(18), fill=ABU)
    pena.text((kiri_teks, y + sisi - 28), "Terima kasih telah berkunjung ke Bejijong.", font=_font(18, True), fill=KAYU)
    y += sisi + 24

    pena.rectangle([0, y, lebar, y + 8], fill=KAYU)
    return _png(gambar.crop((0, 0, lebar, y + 8)))


def buat_poster_qr_png(url: str, judul: str = "Bagaimana kunjungan Anda hari ini?",
                       subjudul: str = "Pindai kode ini untuk memberi penilaian 1 sampai 5 bintang. Cukup 20 detik, tanpa login.") -> bytes | None:
    """Poster A5 (PNG 1240 x 1748 px) berisi kode QR survei kepuasan, siap dicetak dan ditempel di pintu keluar."""
    if not ADA_GAMBAR or not ADA_QR or not url:
        return None
    lebar, tinggi = 1240, 1748
    gambar = Image.new("RGB", (lebar, tinggi), KREM)
    pena = ImageDraw.Draw(gambar)
    pena.rectangle([0, 0, lebar, 300], fill=TERAKOTA)
    pena.rectangle([0, 300, lebar, 322], fill=EMAS)
    pena.text((lebar // 2, 96), NAMA_DESA.upper(), font=_font(44, True), fill=EMAS, anchor="mm")
    pena.text((lebar // 2, 190), "Survei Kepuasan Pengunjung", font=_font(70, True), fill="white", anchor="mm")

    y = 420
    for baris in _bungkus(pena, judul, _font(66, True), lebar - 200):
        pena.text((lebar // 2, y), baris, font=_font(66, True), fill=TERAKOTA, anchor="mm")
        y += 84
    y += 20
    for baris in _bungkus(pena, subjudul, _font(38), lebar - 260):
        pena.text((lebar // 2, y), baris, font=_font(38), fill=KAYU, anchor="mm")
        y += 54

    sisi = 660
    kiri, atas = (lebar - sisi) // 2, y + 50
    pena.rounded_rectangle([kiri - 36, atas - 36, kiri + sisi + 36, atas + sisi + 36], radius=34, fill="white", outline=EMAS, width=8)
    _tempel_qr(gambar, url, kiri, atas, sisi)
    y = atas + sisi + 100
    pena.text((lebar // 2, y), "★ ★ ★ ★ ★", font=_font(76, True), fill=EMAS, anchor="mm")
    y += 90
    tampil_url = url if len(url) <= 58 else url[:55] + "..."
    pena.text((lebar // 2, y), tampil_url, font=_font(30), fill=ABU, anchor="mm")
    pena.rectangle([0, tinggi - 30, lebar, tinggi], fill=KAYU)
    return _png(gambar)


# ============================================================================
# PDF laporan bulanan
# ============================================================================
_GANTI = {"–": "-", "—": "-", "‒": "-", "×": "x", "·": "-", "•": "-", "’": "'", "‘": "'", "“": '"', "”": '"',
          "…": "...", "≥": ">=", "≤": "<=", "→": "->", "▲": "naik", "▼": "turun", " ": " ", "★": "*", "✓": "v"}


def _bersih(teks) -> str:
    """Teks aman untuk font inti PDF (latin-1): simbol umum diganti padanannya, karakter lain (emoji) dibuang."""
    teks = str(teks if teks is not None else "")
    for lama, baru in _GANTI.items():
        teks = teks.replace(lama, baru)
    return teks.encode("latin-1", "ignore").decode("latin-1")


if ADA_PDF:
    class _Laporan(FPDF):
        """FPDF dengan kop dan kaki halaman bertema Majapahit."""
        judul_kaki = ""

        def header(self):
            if self.page_no() == 1:
                return
            self.set_fill_color(*TERAKOTA)
            self.rect(0, 0, 210, 10, "F")
            self.set_fill_color(*EMAS)
            self.rect(0, 10, 210, 1, "F")
            self.set_y(14)

        def footer(self):
            self.set_y(-12)
            self.set_draw_color(*GARIS)
            self.line(15, self.get_y(), 195, self.get_y())
            self.set_font("Helvetica", "", 8)
            self.set_text_color(*ABU)
            self.cell(150, 8, _bersih(self.judul_kaki), align="L")
            self.cell(30, 8, f"Halaman {self.page_no()} / {{nb}}", align="R")


def _kotak_teks(pdf, teks: str, lebar: float, tinggi_baris: float, maks_ukuran: float, min_ukuran: float, gaya: str = "B") -> float:  # noqa: ARG001
    """Mengatur ukuran font agar `teks` muat dalam `lebar`; mengembalikan ukuran yang dipakai."""
    ukuran = maks_ukuran
    pdf.set_font("Helvetica", gaya, ukuran)
    while pdf.get_string_width(teks) > lebar and ukuran > min_ukuran:
        ukuran -= 0.5
        pdf.set_font("Helvetica", gaya, ukuran)
    return ukuran


def _judul_bagian(pdf, teks: str) -> None:
    if pdf.get_y() > 255:
        pdf.add_page()
    pdf.ln(3)
    pdf.set_font("Helvetica", "B", 12)
    pdf.set_text_color(*TERAKOTA)
    pdf.cell(0, 7, _bersih(teks), new_x="LMARGIN", new_y="NEXT")
    pdf.set_draw_color(*EMAS)
    pdf.set_line_width(0.6)
    pdf.line(15, pdf.get_y(), 45, pdf.get_y())
    pdf.set_line_width(0.2)
    pdf.ln(2.5)
    pdf.set_text_color(*TEKS)


def _paragraf(pdf, teks: str, ukuran: float = 9.5, gaya: str = "", indent: float = 0, tinggi: float = 5) -> None:
    pdf.set_font("Helvetica", gaya, ukuran)
    pdf.set_text_color(*TEKS)
    pdf.set_x(15 + indent)
    pdf.multi_cell(180 - indent, tinggi, _bersih(teks), new_x="LMARGIN", new_y="NEXT")


def _tabel(pdf, kolom: list[str], baris: list[list], lebar: list[float], rata: list[str] | None = None) -> None:
    """Tabel sederhana dengan kepala terakota dan baris selang-seling. Teks terlalu panjang dipotong dengan '...'."""
    rata = rata or ["L"] + ["R"] * (len(kolom) - 1)
    tinggi = 6.2

    def kepala():
        pdf.set_font("Helvetica", "B", 8.5)
        pdf.set_fill_color(*TERAKOTA)
        pdf.set_text_color(255, 255, 255)
        for nama, w, a in zip(kolom, lebar, rata):
            pdf.cell(w, tinggi, _bersih(nama), border=0, align=a, fill=True)
        pdf.ln(tinggi)

    if pdf.get_y() + tinggi * 3 > 275:
        pdf.add_page()
    kepala()
    pdf.set_font("Helvetica", "", 8.5)
    for i, isi in enumerate(baris):
        if pdf.get_y() + tinggi > 277:
            pdf.add_page()
            kepala()
            pdf.set_font("Helvetica", "", 8.5)
        pdf.set_fill_color(*(KREM_TUA if i % 2 == 0 else (255, 255, 255)))
        pdf.set_text_color(*TEKS)
        for nilai, w, a in zip(isi, lebar, rata):
            teks = _bersih(nilai)
            while pdf.get_string_width(teks) > w - 2 and len(teks) > 3:
                teks = teks[:-4] + "..." if len(teks) > 6 else teks[:-1]
            pdf.cell(w, tinggi, teks, border=0, align=a, fill=True)
        pdf.ln(tinggi)
    pdf.ln(1)


def _grafik_batang(pdf, judul: str, data: list[tuple[str, float]], tinggi: float = 42) -> None:
    """Grafik batang vertikal sederhana (digambar dengan persegi panjang, tanpa pustaka grafik tambahan)."""
    if not data:
        return
    if pdf.get_y() + tinggi + 14 > 275:
        pdf.add_page()
    pdf.set_font("Helvetica", "B", 9)
    pdf.set_text_color(*KAYU)
    pdf.cell(0, 5, _bersih(judul), new_x="LMARGIN", new_y="NEXT")
    kiri, atas, lebar = 15, pdf.get_y() + 2, 180
    pdf.set_fill_color(255, 255, 255)
    pdf.set_draw_color(*GARIS)
    pdf.rect(kiri, atas, lebar, tinggi, "D")
    maks = max(v for _, v in data) or 1
    n = len(data)
    slot = (lebar - 6) / n
    lebar_batang = max(min(slot * 0.68, 9), 1.2)
    area = tinggi - 11
    ukuran_label = 6.5 if n <= 16 else 5.5
    for i, (label, nilai) in enumerate(data):
        t = area * nilai / maks
        x = kiri + 3 + i * slot + (slot - lebar_batang) / 2
        pdf.set_fill_color(*(EMAS if nilai == maks and nilai > 0 else TERAKOTA))
        if t > 0:
            pdf.rect(x, atas + 3 + (area - t), lebar_batang, t, "F")
        if n <= 16 or i % 2 == 0:
            pdf.set_font("Helvetica", "", ukuran_label)
            pdf.set_text_color(*ABU)
            pdf.set_xy(kiri + 3 + i * slot - 2, atas + tinggi - 6)
            pdf.cell(slot + 4, 4, _bersih(label), align="C")
    pdf.set_y(atas + tinggi + 3)


def buat_laporan_pdf(lap: dict) -> bytes | None:
    """
    Laporan bulanan siap cetak (A4). Kunci `lap`:
      bulan (teks), sumber, simulasi (bool), dibuat (teks), dibuat_oleh,
      kpi        : list (label, nilai, keterangan)
      target     : None atau dict(teks=..., persen=0..1 atau None)
      insight    : list teks polos
      grafik     : None atau dict(judul=..., data=[(label, nilai), ...])
      tabel      : list dict(judul, kolom, baris, lebar, rata opsional)
      rekomendasi: list (prioritas, judul, isi)
      catatan    : list teks (batasan data, cara membaca)
      pejabat    : dict(kepala_desa=..., pengelola=...) opsional untuk blok tanda tangan
    Mengembalikan None bila fpdf2 belum terpasang.
    """
    if not ADA_PDF:
        return None
    pdf = _Laporan(orientation="P", unit="mm", format="A4")
    pdf.judul_kaki = f"{NAMA_DESA} | Laporan {lap['bulan']}" + (" | DATA SIMULASI" if lap.get("simulasi") else "")
    pdf.alias_nb_pages()
    pdf.set_margins(15, 15, 15)
    pdf.set_auto_page_break(auto=True, margin=16)
    pdf.set_title(_bersih(f"Laporan Bulanan {lap['bulan']} - {NAMA_DESA}"))
    pdf.set_author(_bersih(NAMA_DESA))
    pdf.add_page()

    # kop
    pdf.set_fill_color(*TERAKOTA)
    pdf.rect(0, 0, 210, 40, "F")
    pdf.set_fill_color(*EMAS)
    pdf.rect(0, 40, 210, 2.2, "F")
    pdf.set_xy(15, 9)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_text_color(*EMAS)
    pdf.cell(0, 5, _bersih(NAMA_DESA.upper()), new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(15)
    pdf.set_font("Helvetica", "B", 20)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 11, "Laporan Bulanan Kunjungan Wisata", new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(15)
    pdf.set_font("Helvetica", "", 11)
    pdf.set_text_color(241, 222, 208)
    pdf.cell(0, 6, _bersih(f"Periode {lap['bulan']}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(15)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.cell(0, 5, _bersih(f"Dibuat {lap['dibuat']} oleh {lap.get('dibuat_oleh', '-')} | Sumber data: {lap['sumber']}"),
             new_x="LMARGIN", new_y="NEXT")
    pdf.set_y(48)

    if lap.get("simulasi"):
        pdf.set_fill_color(255, 246, 219)
        pdf.set_draw_color(*EMAS)
        pdf.set_text_color(*KAYU)
        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(180, 8, "DATA SIMULASI UNTUK PRESENTASI - BUKAN DATA ASLI DESA", border=1, align="C", fill=True,
                 new_x="LMARGIN", new_y="NEXT")
        pdf.ln(3)

    # kartu KPI (maksimal 4 per baris)
    kpi = lap.get("kpi", [])
    if kpi:
        jumlah = min(len(kpi), 4)
        jarak = 4
        lebar_k = (180 - jarak * (jumlah - 1)) / jumlah
        atas = pdf.get_y()
        for i, (label, nilai, ket) in enumerate(kpi[:jumlah]):
            x = 15 + i * (lebar_k + jarak)
            pdf.set_fill_color(255, 255, 255)
            pdf.set_draw_color(*GARIS)
            pdf.rect(x, atas, lebar_k, 25, "DF")
            pdf.set_fill_color(*TERAKOTA)
            pdf.rect(x, atas, 1.8, 25, "F")
            pdf.set_xy(x + 4, atas + 2)
            pdf.set_font("Helvetica", "B", 7.5)
            pdf.set_text_color(*KAYU)
            pdf.cell(lebar_k - 5, 4, _bersih(label))
            _kotak_teks(pdf, _bersih(nilai), lebar_k - 6, 7, 13, 8)
            pdf.set_xy(x + 4, atas + 8)
            pdf.set_text_color(*TEKS)
            pdf.cell(lebar_k - 5, 7, _bersih(nilai))
            pdf.set_xy(x + 4, atas + 16)
            pdf.set_font("Helvetica", "", 7)
            pdf.set_text_color(*ABU)
            ket_bersih = _bersih(ket)
            while pdf.get_string_width(ket_bersih) > lebar_k - 6 and len(ket_bersih) > 4:
                ket_bersih = ket_bersih[:-4] + "..."
            pdf.cell(lebar_k - 5, 4, ket_bersih)
        pdf.set_y(atas + 29)

    # target
    target = lap.get("target")
    if target:
        _judul_bagian(pdf, "Target pendapatan bulan ini")
        persen = target.get("persen")
        if persen is not None:
            atas = pdf.get_y()
            pdf.set_fill_color(243, 233, 223)
            pdf.rect(15, atas, 180, 5, "F")
            pdf.set_fill_color(*TERAKOTA)
            pdf.rect(15, atas, 180 * min(max(persen, 0), 1), 5, "F")
            pdf.set_y(atas + 7)
        _paragraf(pdf, target["teks"])

    # insight
    if lap.get("insight"):
        _judul_bagian(pdf, "Insight otomatis dari data")
        for baris in lap["insight"]:
            _paragraf(pdf, "-  " + baris, indent=1, tinggi=5.2)
            pdf.ln(0.8)

    if lap.get("grafik"):
        pdf.ln(2)
        _grafik_batang(pdf, lap["grafik"]["judul"], lap["grafik"]["data"])

    for tabel in lap.get("tabel", []):
        _judul_bagian(pdf, tabel["judul"])
        if tabel["baris"]:
            _tabel(pdf, tabel["kolom"], tabel["baris"], tabel["lebar"], tabel.get("rata"))
        else:
            _paragraf(pdf, "Belum ada data untuk bagian ini.", gaya="I")

    if lap.get("rekomendasi"):
        _judul_bagian(pdf, "Rekomendasi tindak lanjut")
        for prioritas, judul, isi in lap["rekomendasi"]:
            if pdf.get_y() > 258:
                pdf.add_page()
            pdf.set_font("Helvetica", "B", 9.5)
            pdf.set_text_color(*TERAKOTA)
            pdf.cell(0, 5.5, _bersih(f"[{prioritas}] {judul}"), new_x="LMARGIN", new_y="NEXT")
            _paragraf(pdf, isi, ukuran=9, indent=3, tinggi=4.8)
            pdf.ln(1.5)

    if lap.get("catatan"):
        _judul_bagian(pdf, "Catatan pembacaan data")
        for baris in lap["catatan"]:
            _paragraf(pdf, "-  " + baris, ukuran=8.5, indent=1, tinggi=4.6)

    # blok tanda tangan
    if pdf.get_y() > 225:
        pdf.add_page()
    pdf.ln(8)
    pejabat = lap.get("pejabat") or {}
    atas = pdf.get_y()
    for x, peran, nama in ((20, "Mengetahui,\nKepala Desa", pejabat.get("kepala_desa", "")),
                           (120, "Dibuat oleh,\nPengelola Desa Wisata", pejabat.get("pengelola", ""))):
        pdf.set_xy(x, atas)
        pdf.set_font("Helvetica", "", 9.5)
        pdf.set_text_color(*TEKS)
        pdf.multi_cell(75, 5, _bersih(peran), align="C", new_x="LEFT", new_y="NEXT")
        pdf.set_xy(x, atas + 30)
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.cell(75, 5, _bersih(nama), align="C")
        pdf.set_draw_color(*TEKS)
        pdf.line(x + 8, atas + 29, x + 67, atas + 29)
    pdf.set_y(atas + 38)
    return bytes(pdf.output())
