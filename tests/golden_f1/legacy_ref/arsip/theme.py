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

import tkinter as tk
from tkinter import ttk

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


def apply(root: tk.Misc) -> None:
    """Pasang gaya ttk dan warna dasar. Panggil sekali setelah Tk dibuat."""
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    # Daftar dropdown Combobox adalah Listbox Tk biasa — ttk TIDAK
    # mewarnainya. Tanpa option_add ini, isi dropdown memakai warna bawaan
    # sistem dan bisa tidak sesuai dengan tema.
    root.option_add("*TCombobox*Listbox.background", BG_LIST)
    root.option_add("*TCombobox*Listbox.foreground", FG)
    root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
    root.option_add("*TCombobox*Listbox.selectForeground", ON_ACCENT)
    root.option_add("*TCombobox*Listbox.font", FONT)

    style.configure("TNotebook", background=BG, borderwidth=0)
    style.configure("TNotebook.Tab", background=BG, foreground=FG_DIM,
                    padding=(22, 8), font=FONT_BOLD, borderwidth=0)
    style.map("TNotebook.Tab",
              background=[("selected", BG_CARD)],
              foreground=[("selected", ACCENT)])

    style.configure("Sub.TNotebook", background=BG_CARD, borderwidth=0)
    style.configure("Sub.TNotebook.Tab", background=BG_ALT, foreground=FG_DIM,
                    padding=(16, 5), font=FONT, borderwidth=0)
    style.map("Sub.TNotebook.Tab",
              background=[("selected", BG_CARD)],
              foreground=[("selected", ACCENT)])

    style.configure("TCombobox", fieldbackground=BG_INPUT, background=BG_BUTTON,
                    foreground=FG, arrowcolor=FG_DIM, bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, padding=3)
    # Combobox readonly merender teksnya sebagai "selected". Tanpa dua baris
    # selectbackground/selectforeground di bawah, Windows menampilkan teks di
    # atas sorotan biru dan tulisannya jadi tidak terbaca.
    style.map(
        "TCombobox",
        fieldbackground=[("readonly", BG_INPUT), ("disabled", BG_ALT)],
        foreground=[("readonly", FG), ("disabled", FG_MUTED)],
        selectbackground=[("readonly", BG_INPUT), ("!focus", BG_INPUT)],
        selectforeground=[("readonly", FG), ("!focus", FG)],
        background=[("readonly", BG_BUTTON), ("active", BORDER)],
        bordercolor=[("focus", ACCENT)],
        arrowcolor=[("disabled", FG_MUTED)],
    )

    style.configure("Treeview", background=BG_LIST, fieldbackground=BG_LIST,
                    foreground=FG, font=FONT_MONO, rowheight=22, borderwidth=0)
    style.map("Treeview", background=[("selected", ACCENT)],
              foreground=[("selected", ON_ACCENT)])
    style.configure("Treeview.Heading", background=BG_ALT, foreground=FG_DIM,
                    font=FONT_BOLD, relief="flat", padding=5, borderwidth=0)
    style.map("Treeview.Heading", background=[("active", BORDER)])

    for orient in ("Vertical", "Horizontal"):
        style.configure(f"{orient}.TScrollbar", background=BG_BUTTON,
                        troughcolor=BG_ALT, arrowcolor=FG_DIM, borderwidth=0,
                        bordercolor=BG_ALT)
        style.map(f"{orient}.TScrollbar", background=[("active", BORDER_STRONG)])
