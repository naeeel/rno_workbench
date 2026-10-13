# [F1] core/theme.py — dipindah dari ssh_app/theme.py (identik dengan versi arsip),
# bagian tanpa tkinter. apply(root) ada di ui/legacy/theme.py.
#!/usr/bin/env python3
"""
theme.py — satu sumber warna dan gaya untuk seluruh aplikasi
=============================================================

Semua warna didefinisikan DI SINI saja. Sebelumnya palet disalin di GUI dan
di chart, dan begitu salah satunya diubah keduanya menyimpang — itu sebabnya
warnanya sempat bercampur.

Aturan kontras tema terang:
  * teks gelap di atas latar terang
  * teks putih HANYA di atas warna aksen pekat
  * garis pembatas selalu lebih gelap dari latar kartu, tidak pernah
    lebih terang

Warna seri chart dipilih supaya tetap terbedakan saat dicetak hitam-putih
dan tidak ada dua yang bersebelahan punya rona serupa.
"""

from __future__ import annotations


# --------------------------------------------------------------------- warna
BG = "#F1F3F5"          # latar jendela
BG_CARD = "#FFFFFF"     # kartu
BG_INPUT = "#FFFFFF"    # kotak isian
BG_LIST = "#FFFFFF"     # tabel, log, daftar
BG_ALT = "#F7F8FA"      # baris selang-seling
BG_BUTTON = "#EAECEF"   # tombol biasa

FG = "#1F2328"          # teks utama
FG_DIM = "#57606A"      # teks pendukung
FG_MUTED = "#8C959F"    # teks nonaktif

ACCENT = "#0B6BCB"      # aksen utama
ACCENT_HOVER = "#0A5CAF"
ON_ACCENT = "#FFFFFF"   # teks di atas aksen

OK = "#1A7F37"
WARN = "#9A6700"
WARN_BG = "#FFF8E5"
ERR = "#C1121F"
ERR_BG = "#FDF0F0"

BORDER = "#D0D7DE"
BORDER_STRONG = "#AFB8C1"
GRID = "#E6E8EB"
AXIS = "#8C959F"

# Sepuluh warna seri. Urutannya sengaja berselang rona supaya dua seri
# berdekatan tidak mirip.
SERIES_COLOURS = [
    "#0B6BCB",  # biru
    "#1A7F37",  # hijau
    "#BF8700",  # kuning tua
    "#C1121F",  # merah
    "#6F42C1",  # ungu
    "#0E7490",  # teal
    "#BC4C00",  # jingga
    "#AD1457",  # magenta
    "#4D5B66",  # abu tua
    "#7D4E24",  # cokelat
]

# ------------------------------------------------------- palet berkas Excel
# Warna untuk keluaran openpyxl (laporan bulanan, draf SSH, rekonsiliasi,
# spesifikasi template). Sebelumnya tiap modul mendefinisikan sendiri, dan
# hijau "baik" sempat punya dua versi berbeda (E2EFDA vs C6E0B4).
#
# openpyxl memakai heks TANPA tanda pagar, jadi nilainya ditulis terpisah
# dari palet layar di atas — bukan disalin ulang.
XL_HEAD_BG = "1F3864"        # latar baris kepala
XL_HEAD_FG = "FFFFFF"        # teks baris kepala
XL_GOOD = "E2EFDA"           # lulus / aman
XL_WARN = "FFF2CC"           # perlu diperiksa
XL_BAD = "F8CBAD"            # gagal / hilang
XL_NEUTRAL = "E7E6E6"        # informasi, bukan vonis
XL_BAND = "D9E1F2"           # baris judul kategori
XL_ALT = "F7F8FA"            # baris selang-seling

XL_FONT = "Arial"            # tersedia di semua Windows tanpa pemasangan
XL_SIZE_BODY = 10
XL_SIZE_TITLE = 13
XL_SIZE_SUB = 11
XL_SIZE_NOTE = 9


def excel_styles():
    """
    Kembalikan gaya openpyxl siap pakai. Dipanggil di dalam fungsi, bukan
    saat impor, supaya modul yang tidak memakai Excel tidak perlu memuat
    openpyxl sama sekali.
    """
    from openpyxl.styles import Font, PatternFill

    fill = lambda code: PatternFill("solid", fgColor=code)
    return {
        "head_fill": fill(XL_HEAD_BG),
        "head_font": Font(name=XL_FONT, bold=True, color=XL_HEAD_FG,
                          size=XL_SIZE_BODY),
        "body": Font(name=XL_FONT, size=XL_SIZE_BODY),
        "title": Font(name=XL_FONT, bold=True, size=XL_SIZE_TITLE),
        "sub": Font(name=XL_FONT, bold=True, size=XL_SIZE_SUB),
        "note": Font(name=XL_FONT, italic=True, size=XL_SIZE_NOTE),
        "good": fill(XL_GOOD),
        "warn": fill(XL_WARN),
        "bad": fill(XL_BAD),
        "neutral": fill(XL_NEUTRAL),
        "band": fill(XL_BAND),
        "alt": fill(XL_ALT),
    }


# --------------------------------------------------------------------- huruf
FONT = ("Segoe UI", 9)
FONT_BOLD = ("Segoe UI", 9, "bold")
FONT_SMALL = ("Segoe UI", 8)
FONT_MONO = ("Consolas", 9)
FONT_TITLE = ("Segoe UI", 12, "bold")


