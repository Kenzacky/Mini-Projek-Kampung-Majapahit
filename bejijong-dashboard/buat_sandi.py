"""
buat_sandi.py
=============
Membuat hash kata sandi untuk akun login aplikasi, supaya kata sandi asli tidak perlu disimpan di Secrets.

Cara memakai (tidak butuh library tambahan):
    python buat_sandi.py                 # tanya username, nama, peran, lalu kata sandi (tidak tampil di layar)
    python buat_sandi.py admin           # username diberikan di baris perintah

Hasilnya berupa potongan TOML. Untuk mencoba di komputer sendiri, skrip menawarkan untuk langsung
menyimpannya ke .streamlit/secrets.toml (jawab y), lalu memeriksa bahwa berkas itu terbaca dan kata sandinya cocok.
Untuk pemakaian online, salin potongan TOML tersebut ke Streamlit Community Cloud > App settings > Secrets.

Hanya hash yang disimpan, bukan kata sandinya. Format hash sama persis dengan yang dibaca app.py
(PBKDF2-HMAC-SHA256, 600.000 putaran, garam acak 16 byte).
"""

import base64
import getpass
import hashlib
import hmac
import os
import re
import sys
from pathlib import Path

ITERASI = 600_000
AWALAN = "pbkdf2_sha256"
MIN_PANJANG = 10


def hash_sandi(sandi: str) -> str:
    garam = os.urandom(16)
    kunci = hashlib.pbkdf2_hmac("sha256", sandi.encode("utf-8"), garam, ITERASI)
    return "$".join((AWALAN, str(ITERASI), base64.b64encode(garam).decode("ascii"), base64.b64encode(kunci).decode("ascii")))


def tanya(pertanyaan: str, bawaan: str = "") -> str:
    jawab = input(f"{pertanyaan}" + (f" [{bawaan}]" if bawaan else "") + ": ").strip()
    return jawab or bawaan


KEPALA_BERKAS = (
    "# Pengaturan rahasia LOKAL. Dibuat oleh buat_sandi.py. Berkas ini sudah masuk .gitignore: jangan diunggah ke GitHub.\n"
    "# Hanya berisi hash kata sandi, bukan kata sandinya. Tanpa DATABASE_URL, data tersimpan di berkas CSV lokal (cukup untuk uji coba).\n\n"
)


def cocok(sandi: str, tersimpan: str) -> bool:
    """Memeriksa kata sandi terhadap hash dengan cara yang sama seperti app.py."""
    try:
        awalan, iterasi, garam, kunci = tersimpan.split("$")
        hitung = hashlib.pbkdf2_hmac("sha256", sandi.encode("utf-8"), base64.b64decode(garam), int(iterasi))
        return awalan == AWALAN and hmac.compare_digest(hitung, base64.b64decode(kunci))
    except (ValueError, TypeError):
        return False


def baca_toml(isi: str):
    """Membaca TOML dengan pustaka yang tersedia (tomllib di Python 3.11+, atau tomli/toml). None bila tidak ada pustakanya."""
    for nama in ("tomllib", "tomli", "toml"):
        try:
            modul = __import__(nama)
        except ImportError:
            continue
        return modul.loads(isi)
    return None


def simpan_lokal(username: str, blok: str, sandi: str) -> None:
    """Menulis blok akun ke .streamlit/secrets.toml di samping skrip ini, lalu memeriksa hasilnya."""
    folder = Path(__file__).resolve().parent / ".streamlit"
    berkas = folder / "secrets.toml"
    if berkas.exists():
        isi = berkas.read_text(encoding="utf-8")
        pola = re.compile(rf"^\[AKUN\.{re.escape(username)}\][^\n]*\n.*?(?=^\[|\Z)", re.M | re.S)
        if pola.search(isi):
            ganti = input(f"Di {berkas} sudah ada akun '{username}'. Ganti dengan yang baru? [y/N]: ").strip().lower()
            if ganti not in ("y", "ya"):
                print("Tidak ada yang diubah. Pakai username lain, atau jalankan lagi dan jawab y.")
                return
            isi = pola.sub("", isi)
        isi = isi.rstrip("\n") + "\n\n" + blok
    else:
        folder.mkdir(exist_ok=True)
        isi = KEPALA_BERKAS + blok
    with open(berkas, "w", encoding="utf-8", newline="\n") as f:
        f.write(isi)
    try:
        os.chmod(berkas, 0o600)
    except OSError:
        pass
    print(f"\nTersimpan di: {berkas}")

    # Pemeriksaan: berkas bisa dibaca dan kata sandi yang barusan diketik cocok dengan hash di dalamnya.
    data = baca_toml(isi)
    if data is None:
        print("(Pustaka pembaca TOML tidak tersedia, pemeriksaan isi dilewati. Aplikasi tetap bisa membacanya.)")
    else:
        akun = (data.get("AKUN") or {}).get(username)
        if akun is None:
            print("PERINGATAN: akun tidak ditemukan setelah menyimpan. Periksa isi berkas itu.")
            return
        print("Pemeriksaan: berkas terbaca dan kata sandi cocok." if cocok(sandi, str(akun.get("sandi_hash", "")))
              else "PERINGATAN: kata sandi tidak cocok dengan hash yang tersimpan. Ulangi dari awal.")
        url = str(data.get("DATABASE_URL", ""))
        if url and ("PROJECT-REF" in url or "KATA-SANDI" in url):
            print("PERINGATAN: DATABASE_URL di berkas itu masih contoh dari secrets.toml.example. Hapus baris itu bila hanya ingin mencoba "
                  "di komputer, atau isi dengan alamat database yang asli.")
    print("\nBerikutnya, di folder yang sama, jalankan:\n    streamlit run app.py")
    print(f"Masuk dengan username '{username}' dan kata sandi yang barusan Anda ketik.")


def main() -> int:
    username = (sys.argv[1] if len(sys.argv) > 1 else tanya("Username (huruf kecil, tanpa spasi), mis. admin")).strip().lower()
    if not re.fullmatch(r"[a-z0-9_.-]{3,32}", username):
        print("Username harus 3-32 karakter: huruf kecil, angka, titik, garis bawah, atau strip.")
        return 1
    nama = tanya("Nama tampilan", username.title())
    print("Peran: ketik 'Admin Desa' untuk hak penuh (ubah tarif, hapus data, kelola data). Peran lain = petugas (melihat dan menginput).")
    peran = tanya("Peran", "Petugas")
    sandi = getpass.getpass("Kata sandi (min. 10 karakter, tidak tampil di layar): ")
    if len(sandi) < MIN_PANJANG:
        print(f"Kata sandi terlalu pendek: minimal {MIN_PANJANG} karakter. Pakai kalimat sandi yang mudah diingat tetapi panjang.")
        return 1
    if sandi != getpass.getpass("Ulangi kata sandi: "):
        print("Kedua isian tidak sama. Ulangi dari awal.")
        return 1
    print("\nBlok akun (jangan ditulis di app.py, jangan di GitHub):\n")
    blok = f'[AKUN.{username}]\nnama = "{nama}"\nperan = "{peran}"\nsandi_hash = "{hash_sandi(sandi)}"\n'
    print(blok)
    print("Bila ada beberapa akun, jalankan skrip ini sekali per akun dan tempel semua blok-nya.")
    print("\nPENTING: skrip hanya MENCETAK blok di atas. Akun baru berlaku setelah blok itu ada di .streamlit/secrets.toml (lokal) atau Secrets (online).")
    if input("Simpan sekarang ke .streamlit/secrets.toml di folder ini untuk dicoba di komputer? [Y/n]: ").strip().lower() in ("", "y", "ya"):
        simpan_lokal(username, blok, sandi)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (KeyboardInterrupt, EOFError):
        print("\nDibatalkan.")
        sys.exit(1)
