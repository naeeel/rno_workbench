# [F1] dipindah dari cluster_siteref_toolkit/ui_app.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ui_app.py — antarmuka baru Cluster Siteref Processor, tab Harian tersambung penuh

CARA PAKAI
    Taruh file ini SEFOLDER dengan app_gui.py, lalu:
        py ui_app.py

APA YANG SUDAH TERSAMBUNG
    Tab Harian  — sepenuhnya, untuk DUA pekerjaan harian sekaligus:
                  (1) 2G / 4G XL / 4G SF lewat app_gui.run_processing()
                  (2) 5G lewat app_gui.run_5g_processing() dengan master Rinjani
                  Keduanya berjalan berurutan dari satu tombol Proses, dan
                  saling independen — kalau salah satu gagal, yang lain tetap
                  dikerjakan dan dilaporkan terpisah.
    Pra-terbang — sepenuhnya. Memakai app_gui.find_csvs(), find_5g_csv(), dan
                  detect_period_type() yang asli, bukan tebakan nama file.

    Satu folder input dipakai untuk 2G/4G/5G sekaligus — ini memang rancangan
    app_gui: find_5g_csv() mendeteksi file 5G lewat header ('Cell Name' +
    'gNodeB Name' tanpa 'MOEntity'), bukan lewat nama file.

    Tab Request / Alat / Arsip masih cangkang. Disengaja: lebih baik satu
    bagian benar-benar bisa dipakai kerja daripada empat bagian setengah jalan.

APA YANG TIDAK DIUBAH
    app_gui.py tidak disentuh sama sekali. File ini hanya mengimpornya.
    Kalau ada yang tidak beres, tutup saja jendela ini dan pakai app lama —
    tidak ada yang perlu di-rollback.

    Golden master juga tetap sah: harness itu menguji run_processing() secara
    headless, jadi UI mana pun yang memanggilnya tidak mengubah apa yang diuji.

UKURAN VISUAL
    Semua angka berasal dari mockup Claude Design ("RNO Tools Mockup.dc.html").
    Ukuran font NEGATIF karena Tkinter menafsirkan angka positif sebagai poin
    sementara mockup memberi piksel; 13px harus ditulis -13, bukan 13.
    Nilai rgba mockup sudah diratakan jadi warna solid (Tkinter tanpa alpha).
"""

from __future__ import annotations

import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, ttk

# ── Impor pipeline ──────────────────────────────────────────────────────────
# Sengaja gagal keras: kalau app_gui tidak ketemu, seluruh tab Harian tidak ada
# gunanya, jadi lebih baik tahu sekarang daripada saat tombol Proses ditekan.
#
# Tapi gagalnya harus MENOLONG. Versi pertama hanya bilang "taruh sefolder"
# tanpa memberitahu di mana ia sudah mencari — itu jalan buntu. Sekarang ia
# mencari di beberapa tempat wajar, menerima path eksplisit, dan kalau tetap
# gagal ia menyebutkan setiap folder yang sudah dicoba.

def _locate_app_gui() -> str | None:
    """Cari folder yang memuat app_gui.py. Kembalikan None kalau tidak ketemu.

    Urutan pencarian, dari yang paling eksplisit:
      1. argumen --app-gui <path>   (file atau folder)
      2. environment APP_GUI_PATH
      3. folder tempat ui_app.py berada
      4. folder kerja saat ini
      5. satu tingkat di atas folder ui_app.py
    """
    cands: list[tuple[str, str]] = []

    argv = sys.argv[1:]
    for i, a in enumerate(argv):
        if a == "--app-gui" and i + 1 < len(argv):
            cands.append(("--app-gui", argv[i + 1]))
        elif a.startswith("--app-gui="):
            cands.append(("--app-gui", a.split("=", 1)[1]))
    if os.environ.get("APP_GUI_PATH"):
        cands.append(("APP_GUI_PATH", os.environ["APP_GUI_PATH"]))

    here = os.path.dirname(os.path.abspath(__file__))
    # engine/ lebih dulu: toolkit membawa mesinnya sendiri yang SUDAH dipatch,
    # jadi tidak lagi bergantung salinan app_gui.py mana yang kebetulan ada di
    # disk. Itu sumber tiga kali kejadian "patch dipasang tapi tidak
    # berpengaruh" — yang disunting bukan yang dijalankan.
    cands += [("engine/ bawaan toolkit", os.path.join(here, "engine")),
              ("folder ui_app.py", here),
              ("folder kerja", os.getcwd()),
              ("induk folder ui_app.py", os.path.dirname(here))]

    global _SEARCHED
    _SEARCHED = []
    for label, raw in cands:
        d = os.path.abspath(raw)
        if os.path.isfile(d):                 # path menunjuk langsung ke file
            d = os.path.dirname(d)
        _SEARCHED.append(f"{label:<24} {d}")
        if os.path.isfile(os.path.join(d, "app_gui.py")):
            return d
    return None


_SEARCHED: list[str] = []
_found = _locate_app_gui()
APP_GUI_DIR = _found or ""
if _found:
    sys.path.insert(0, _found)

try:
    import app_gui
except Exception as _e:                                    # pragma: no cover
    import tkinter.messagebox as _mb
    _lines = "\n".join(f"  {x}" for x in _SEARCHED)
    _msg = (
        "ui_app.py tidak menemukan app_gui.py.\n\n"
        "Sudah dicari di:\n" + _lines + "\n\n"
        "Dua cara memperbaikinya:\n\n"
        "1. Salin ui_app.py ke folder yang memuat app_gui.py\n"
        "   (mis. D:\\KERJA\\testing app\\v6\\)\n\n"
        "2. Atau tunjuk langsung:\n"
        "   py ui_app.py --app-gui \"D:\\KERJA\\testing app\\v6\"\n\n"
        f"Rincian teknis: {_e}"
    )
    print(_msg)                                # tampil juga di terminal
    try:
        _r = tk.Tk(); _r.withdraw()
        _mb.showerror("app_gui.py tidak ketemu", _msg)
    except Exception:
        pass
    raise SystemExit(1)

import json
import pandas as pd

APP_TITLE = "Cluster Siteref Processor"
RAIL_TITLE = "RNO TOOLS"
PREFS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "config", "ui_prefs.json")

# ── Warna (dari mockup) ─────────────────────────────────────────────────────
BG, BG_RAIL, BG_CARD, BG_INPUT, BG_LOG = "#1F1F1F", "#181818", "#272727", "#333333", "#141414"
FG, FG_DIM, ACCENT, OK, WARN, ERR, BORDER = ("#E8E8E8", "#9A9A9A", "#4CC2FF",
                                             "#6CCB5F", "#E8B339", "#FF6B6B", "#3A3A3A")
# rgba mockup diratakan di atas BG_CARD
WARN_BG, WARN_BD = "#3E3829", "#6B582D"
OK_BG, OK_BD = "#2F3B2E", "#3F603B"
ERR_BG, ERR_BD = "#3B2A2A", "#6B3F3F"
TAG_APP, TAG_MAN = "#36657D", "#745F2E"

# ── Font: NEGATIF = piksel ──────────────────────────────────────────────────
UI, UI_SEMI, MONO = "Segoe UI", "Segoe UI Semibold", "Cascadia Mono"
F_TITLE, F_CARD = (UI_SEMI, -20), (UI_SEMI, -14)
F_BODY, F_SMALL, F_SMALL_B = (UI, -13), (UI, -12), (UI_SEMI, -12)
F_TAG, F_LOG = (UI_SEMI, -11), (MONO, -12)

# ── Ukuran ──────────────────────────────────────────────────────────────────
RAIL_W, RAIL_HEAD_H, PAD_X, PAD_Y, CARD_PAD = 190, 48, 24, 20, 16
ROW_H, LBL_W, CHG_W = 30, 130, 50
COL_TECH, COL_PERIOD, COL_ROWS, CELL_PAD, STATUS_H = 90, 90, 80, 8, 32

LOG_COLORS = {"info": FG, "ok": OK, "warn": WARN, "err": ERR, "error": ERR,
              "dim": FG_DIM}


# ════════════════════════════════════════════════════════════════════════════
#  Primitif
# ════════════════════════════════════════════════════════════════════════════

def hline(master):
    tk.Frame(master, bg=BORDER, height=1).pack(fill="x")


# ── Penyaring hasil TQL ─────────────────────────────────────────────────────
# generate_tql() di app_gui yang BELUM di-patch tidak memisahkan sel XL dari SF:
# tql_4g_sf dibangun dari SELURUH sel 4G di bawah tower, sehingga nama format
# XL ('JK4G09_4473223E9_1') ikut masuk ke query SF.
#
# Diskriminatornya sudah ada di app_gui sejak awal — _SF_CELL_PREFIX — hanya
# tidak pernah dipakai untuk memisahkan. Fungsi di bawah menerapkannya di sisi
# UI, dengan membaca kembali nama-nama dari string TQL yang dihasilkan.
#
# Kalau patches/patch_01_tql_sf_xl.py SUDAH dipasang, fungsi ini tidak menemukan
# apa pun untuk dibuang dan menjadi no-op. Jadi aman dipakai dalam dua keadaan.

_SF_CELL_PREFIX = re.compile(r"^[ZNH][A-Z]{2,6}[\d_]", re.IGNORECASE)
_TQL_NAME = re.compile(r"contains\s+'([^']*)'")
# Base entity ID SAH dalam dua bentuk, sesuai docstring extract_base_entity():
#     angka murni      4412956E
#     alfanumerik      441PX218E · 441PL040E · 441A291E · 443PX417E
# Versi pertama saya hanya menerima angka murni, sehingga site beralamat
# alfanumerik kehilangan seluruh TQL XL-nya. Pola ini mengikuti kontrak
# fungsi aslinya: mulai angka, boleh memuat huruf, berakhir 'E', panjang >= 6.
_XL_BASE = re.compile(r"^\d[A-Z0-9]*E$", re.IGNORECASE)


def _base_valid(x: str) -> bool:
    return bool(_XL_BASE.match(x or "")) and len(x) >= 6


def split_sf_tql(tql_sf: str):
    """Buang nama sel non-SF dari TQL SF.

    Kembalikan (tql_bersih, jumlah_sf, daftar_xl_yang_dibuang).
    """
    names = _TQL_NAME.findall(tql_sf or "")
    if not names:
        return tql_sf or "", 0, []
    sf = [n for n in names if _SF_CELL_PREFIX.match(n)]
    xl = [n for n in names if not _SF_CELL_PREFIX.match(n)]
    if not xl:
        return tql_sf, len(sf), []          # sudah bersih — patch terpasang
    rebuilt = " or\n".join(
        f"\"[4G Cell FDD_SF]MO Entity Name\" contains '{n}'" for n in sf)
    return rebuilt, len(sf), xl


def clean_xl_tql(tql_xl: str):
    """Buang base entity ID yang bentuknya tidak wajar dari TQL XL.

    Tanpa patch, extract_base_entity() juga dijalankan atas nama SF, yang bisa
    menghasilkan potongan tak berbentuk. Base ID yang sah selalu <angka>E.
    """
    ids = _TQL_NAME.findall(tql_xl or "")
    if not ids:
        return tql_xl or "", 0, []
    good = [i for i in ids if _base_valid(i)]
    bad = [i for i in ids if not _base_valid(i)]
    if not bad:
        return tql_xl, len(good), []
    rebuilt = " or\n".join(
        f"\"[4G Cell FDD]MO Entity ID\" contains '{i}'" for i in good)
    return rebuilt, len(good), bad



def build_2g_cell_tql(cache_path, sites):
    """TQL 2G berbasis SEL, bukan MSC.

    generate_tql() di app_gui menghasilkan TQL 2G memakai tabel [MSC] dengan
    kode site. Contoh TQL asli menunjukkan yang dipakai sebenarnya:

        "[2G Cell]MO Entity Name" in ('12847','2GJK_241A284L1_12847','BD12847', ...)

    Nilainya campuran TIGA bentuk untuk sel yang sama:
        CI polos              12847
        nama MOEntity penuh   2GJK_241A284L1_12847
        prefiks + CI          BD57327 · JK49881

    Ketiganya sudah ada di siteref sebagai MOEntity terpisah (827 + 662 + 129
    = 1.618 pada cache Karawang, persis jumlah sel 2G-nya), jadi tidak perlu
    diturunkan — cukup dikumpulkan.

    Penyaringnya memakai 'bukan 4G' karena _is_2g_cell() hanya mengenali
    bentuk '2GJK_...' dan melewatkan dua bentuk lainnya. Terverifikasi:
    bukan-4G = 1.618, 4G = 8.091, total 9.709.

    Kembalikan (tql, jumlah_sel, daftar_site_tanpa_sel_2g).
    """
    try:
        lookup, _mo2c, _cl, _meta = app_gui.load_cache(cache_path)
    except Exception:
        return "", 0, []

    tower = {}
    for mo, info in lookup.items():
        t = (info.get("tower") or "").strip()
        if t:
            tower.setdefault(t, []).append(mo)

    cells, kosong = [], []
    for s in sites:
        punya = [c for c in tower.get(s, []) if not app_gui._is_4g_cell(c)]
        if punya:
            cells.extend(punya)
        else:
            kosong.append(s)
    if not cells:
        return "", 0, kosong
    urut = sorted(set(cells))
    isi = ",".join(f"'{c}'" for c in urut)
    return f'"[2G Cell]MO Entity Name" in ({isi})', len(urut), kosong



# ── Site by Request — pemeriksaan yang TIDAK ada di app lama ────────────────

def parse_mapping_with_warnings(text):
    """Bungkus parse_site_moentity_paste dan laporkan yang dibuang diam-diam.

    Parser aslinya mengabaikan setiap baris SEBELUM header site pertama —
    perilaku yang benar, tapi tanpa suara. Kalau seseorang menempel daftar
    MOEntity lebih dulu lalu site-nya, seluruh baris awal hilang tanpa jejak.
    """
    mapping = app_gui.parse_site_moentity_paste(text or "")
    yatim, ketemu_site = [], False
    for baris in (text or "").splitlines():
        b = baris.strip()
        if not b:
            continue
        if app_gui._SITE_CODE_RE.match(b):
            ketemu_site = True
            continue
        if not ketemu_site:
            yatim.append(b)
    return mapping, yatim


def cek_operator_vs_namafile(paths):
    """Bandingkan kolom Operator dengan nama file, seperti Tab 1 lakukan.

    run_site_request_processing() menentukan SF/XL HANYA dari '_SF' di nama
    file, dan tidak pernah memeriksa isi kolom Operator. Tab 1 memeriksanya
    dan memperingatkan — pada data nyata pernah muncul 330 baris ber-Operator
    'SF' di dalam file yang namanya XL. Di Site by Request peringatan itu
    tidak pernah terbit, jadi diperiksa di sini.
    """
    pesan = []
    for p in paths:
        nama = os.path.basename(p)
        file_sf = "_SF" in nama.upper()
        try:
            d = pd.read_csv(p, usecols=lambda c: "operator" in str(c).lower(),
                            nrows=200000, low_memory=False)
        except Exception:
            continue
        if d.empty or not len(d.columns):
            continue
        kol = d.columns[0]
        v = d[kol].astype(str).str.strip().str.upper()
        n_sf = int((v == "SF").sum())
        n_xl = int(v.isin(["XL", "XLSMART"]).sum())
        if file_sf and n_xl:
            pesan.append(f"⚠ {nama}: {n_xl:,} baris ber-Operator XL padahal nama file SF.")
        elif not file_sf and n_sf:
            pesan.append(f"⚠ {nama}: {n_sf:,} baris ber-Operator SF padahal nama file XL. "
                         f"Site by Request menentukan SF/XL dari NAMA FILE saja, jadi "
                         f"baris ini akan diperlakukan sebagai XL.")
    return pesan



# ── Peringatan berjumlah ribuan ────────────────────────────────────────────
# Pada satu cluster berisi 1.138 site, generate_tql menghasilkan ribuan
# peringatan "Could not extract base entity from: ZJKT..." — satu per sel SF.
# Itu BUKAN kesalahan: extract_base_entity memang hanya mengenali format XL,
# dan sel SF wajar tidak cocok. Tapi menampilkan semuanya membuat kotak
# peringatan tumbuh sampai blok TQL terdorong keluar layar.
#
# Terukur pada 375 site: 1.939 peringatan, 1.939-nya sejenis.

_WARN_SF_BASE = re.compile(r"could not extract base entity", re.IGNORECASE)


def ringkas_peringatan(warnings, batas=6):
    """(baris_ringkas, semua_baris_untuk_log).

    Peringatan sejenis dikelompokkan dan dihitung, bukan didaftar satu per
    satu. Rinciannya tetap utuh — dikirim ke dok log yang memang bisa
    digulir, disaring, dan disimpan.
    """
    warnings = [str(w) for w in (warnings or [])]
    if not warnings:
        return [], []
    sf = [w for w in warnings if _WARN_SF_BASE.search(w)]
    lain = [w for w in warnings if not _WARN_SF_BASE.search(w)]

    ringkas = []
    if sf:
        ringkas.append(
            f"{len(sf):,} sel tidak punya base entity format XL — wajar untuk "
            f"sel SF, dan tidak memengaruhi TQL SF. Rinciannya ada di log.")
    for w in lain[:batas]:
        ringkas.append(w)
    if len(lain) > batas:
        ringkas.append(f"... dan {len(lain) - batas:,} peringatan lain, "
                       f"selengkapnya di log.")
    return ringkas, warnings


# ── TQL yang sangat panjang ────────────────────────────────────────────────
# Pada 375 site, tql_4g_sf mencapai 534.301 karakter. Memuat setengah megabita
# ke widget Text membuat tampilan tersendat dan praktis tidak terbaca. Dan
# TQL sepanjang itu tidak bisa ditempel utuh ke PMOWS: batasnya 64 entity
# filter per query.

PRATINJAU_MAKS = 4000


def potong_pratinjau(text, maks=PRATINJAU_MAKS):
    """(teks_tampil, dipotong, jumlah_entri)."""
    text = text or ""
    n = text.count(" or\n") + (1 if text.strip() else 0)
    if len(text) <= maks:
        return text, False, n
    return text[:maks].rsplit(" or", 1)[0] + " or ...", True, n


class Card(tk.Frame):
    def __init__(self, master, title=None, padx=CARD_PAD, pady=CARD_PAD, **kw):
        super().__init__(master, bg=BG_CARD, highlightbackground=BORDER,
                         highlightcolor=BORDER, highlightthickness=1, bd=0, **kw)
        self.inner = tk.Frame(self, bg=BG_CARD)
        self.inner.pack(fill="both", expand=True, padx=padx, pady=pady)
        if title:
            tk.Label(self.inner, text=title, bg=BG_CARD, fg=FG, font=F_CARD,
                     anchor="w").pack(fill="x", pady=(0, 10))


class Btn(tk.Frame):
    def __init__(self, master, text, command=None, primary=False, bg=BG_CARD):
        super().__init__(master, bg=ACCENT if primary else BORDER, bd=0,
                         highlightthickness=0)
        self._fill = ACCENT if primary else bg
        self._fg = "#0A0A0A" if primary else FG
        self.lbl = tk.Label(self, text=text, bg=self._fill, fg=self._fg,
                            font=F_SMALL, cursor="hand2", padx=16, pady=6)
        self.lbl.pack(padx=1, pady=1)
        self._cmd, self._on = command, True
        self.lbl.bind("<Button-1>", self._click)

    def _click(self, _e=None):
        if self._on and self._cmd:
            self._cmd()

    def enable(self, on=True):
        self._on = on
        self.lbl.config(fg=self._fg if on else FG_DIM,
                        cursor="hand2" if on else "arrow")

    def set_text(self, t):
        self.lbl.config(text=t)


class PathRow(tk.Frame):
    def __init__(self, master, label, value="", on_change=None, pick="dir",
                 last=False):
        super().__init__(master, bg=BG_CARD)
        self.value, self.on_change, self.pick = value, on_change, pick
        row = tk.Frame(self, bg=BG_CARD, height=ROW_H)
        row.pack(fill="x"); row.pack_propagate(False)

        lw = tk.Frame(row, bg=BG_CARD, width=LBL_W)
        lw.pack(side="left", fill="y"); lw.pack_propagate(False)
        tk.Label(lw, text=label, bg=BG_CARD, fg=FG, font=F_BODY,
                 anchor="w").pack(fill="both", expand=True)

        cw = tk.Frame(row, bg=BG_CARD, width=CHG_W)
        cw.pack(side="right", fill="y"); cw.pack_propagate(False)
        lk = tk.Label(cw, text="ganti", bg=BG_CARD, fg=ACCENT, font=F_BODY,
                      cursor="hand2", anchor="e")
        lk.pack(fill="both", expand=True)
        lk.bind("<Button-1>", lambda e: self._pick())

        self.lbl = tk.Label(row, text=self._short(), bg=BG_CARD, fg=FG_DIM,
                            font=F_BODY, anchor="w")
        self.lbl.pack(side="left", fill="both", expand=True)
        if not last:
            hline(self)

    def _short(self):
        if not self.value:
            return "— belum dipilih —"
        p = self.value.replace("\\", "/")
        parts = p.split("/")
        return p if len(parts) <= 3 else ".../" + "/".join(parts[-2:])

    def _pick(self):
        v = (filedialog.askdirectory(initialdir=self.value or None)
             if self.pick == "dir"
             else filedialog.askopenfilename(
                 initialdir=os.path.dirname(self.value) if self.value else None,
                 filetypes=[("Cache siteref", "*.json"), ("Semua file", "*.*")]))
        if v:
            self.set(v)
            if self.on_change:
                self.on_change(v)

    def set(self, v):
        self.value = v
        self.lbl.config(text=self._short())


class ChoiceRow(tk.Frame):
    """Baris pilihan ringkas, bentuknya sejajar dengan PathRow.

    Dipakai untuk export_level 5G ('per_cluster' / 'per_area'). Sengaja tidak
    memakai Radiobutton karena tingginya tidak bisa dikunci ke 30px.
    """

    def __init__(self, master, label, options, value, on_change=None, last=False):
        super().__init__(master, bg=BG_CARD)
        self.value, self.on_change, self._lbls = value, on_change, {}
        row = tk.Frame(self, bg=BG_CARD, height=ROW_H)
        row.pack(fill="x"); row.pack_propagate(False)

        lw = tk.Frame(row, bg=BG_CARD, width=LBL_W)
        lw.pack(side="left", fill="y"); lw.pack_propagate(False)
        tk.Label(lw, text=label, bg=BG_CARD, fg=FG, font=F_BODY,
                 anchor="w").pack(fill="both", expand=True)

        holder = tk.Frame(row, bg=BG_CARD)
        holder.pack(side="left", fill="both", expand=True)
        for key, text in options:
            l = tk.Label(holder, text=text, bg=BG_CARD, font=F_BODY,
                         cursor="hand2", padx=0)
            l.pack(side="left", padx=(0, 16))
            l.bind("<Button-1>", lambda e, k=key: self.set(k))
            self._lbls[key] = l
        self._paint()
        if not last:
            hline(self)

    def _paint(self):
        for k, l in self._lbls.items():
            l.config(fg=ACCENT if k == self.value else FG_DIM)

    def set(self, key):
        self.value = key
        self._paint()
        if self.on_change:
            self.on_change(key)


class ScrollArea(tk.Frame):
    """Area yang bisa digulir vertikal.

    Tkinter tidak punya scroll bawaan untuk Frame — harus lewat Canvas yang
    memuat Frame di dalamnya. Tanpa ini, isi yang lebih tinggi dari jendela
    terdorong keluar layar tanpa jejak: tidak ada scrollbar, tidak ada tanda
    bahwa masih ada isi di bawah. Persis yang terjadi pada tiga blok TQL —
    hanya 2G yang terlihat.
    """

    def __init__(self, master, bg=BG):
        super().__init__(master, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.bar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self._on_scroll)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._resize_region)
        self.canvas.bind("<Configure>",
                         lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        # Roda mouse hanya diikat saat kursor berada di area ini, supaya tidak
        # merebut scroll dari widget lain.
        self.canvas.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", self._wheel))
        self.canvas.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))

    def _resize_region(self, _e=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_scroll(self, lo, hi):
        """Sembunyikan scrollbar kalau isinya muat — jangan pamer ruang kosong."""
        if float(lo) <= 0.0 and float(hi) >= 1.0:
            self.bar.pack_forget()
        else:
            self.bar.pack(side="right", fill="y")
        self.bar.set(lo, hi)

    def _wheel(self, e):
        self.canvas.yview_scroll(int(-e.delta / 120), "units")

    def clear(self):
        for w in self.inner.winfo_children():
            w.destroy()
        self.canvas.yview_moveto(0)


class MessageBox(tk.Frame):
    def __init__(self, master):
        super().__init__(master, bg=BG_CARD)
        self.box = tk.Frame(self, bg=OK_BG, highlightbackground=OK_BD,
                            highlightcolor=OK_BD, highlightthickness=1, bd=0)
        self.box.pack(fill="x", pady=(10, 0))
        self.lbl = tk.Label(self.box, text="", bg=OK_BG, fg=OK, font=F_BODY,
                            anchor="w", justify="left", wraplength=740)
        self.lbl.pack(fill="x", padx=12, pady=10)

    def show(self, lines, level="ok"):
        bg, bd, fg = {"ok": (OK_BG, OK_BD, OK),
                      "warn": (WARN_BG, WARN_BD, WARN),
                      "err": (ERR_BG, ERR_BD, ERR)}[level]
        self.box.config(bg=bg, highlightbackground=bd, highlightcolor=bd)
        self.lbl.config(bg=bg, fg=fg,
                        text="\n".join(lines) if isinstance(lines, list) else lines)


# ════════════════════════════════════════════════════════════════════════════
#  Pra-terbang — memakai fungsi asli app_gui
# ════════════════════════════════════════════════════════════════════════════

def _count_rows(path):
    """Hitung baris data tanpa memuat file ke memori."""
    try:
        n = 0
        with open(path, "rb") as f:
            while True:
                b = f.read(1 << 20)
                if not b:
                    break
                n += b.count(b"\n")
        return max(n - 1, 0)
    except Exception:
        return -1


def preflight_scan(input_dir):
    """Klasifikasi isi folder input memakai find_csvs() + detect_period_type().

    Mengembalikan (baris, masalah, level).

    Catatan: kalau PATCH C sudah terpasang, find_csvs() akan MELEMPAR
    ValueError untuk folder campur periode. Itu ditangkap di sini dan
    ditampilkan sebagai pesan, bukan dibiarkan menjatuhkan UI. Kalau PATCH C
    belum terpasang, pemeriksaan periode di bawah tetap menangkapnya di
    tingkat UI — jadi peringatannya muncul either way.
    """
    rows, problems = [], []
    if not input_dir or not os.path.isdir(input_dir):
        return rows, ["Folder input belum dipilih."], "warn"

    try:
        csvs = app_gui.find_csvs(input_dir)
    except ValueError as e:                     # penjaga PATCH C
        return rows, [str(e)], "err"
    except Exception as e:
        return rows, [f"Gagal memindai folder: {e}"], "err"

    # File 5G dideteksi lewat header ('Cell Name' + 'gNodeB Name' tanpa
    # 'MOEntity'), bukan lewat nama file — jadi ia bisa berada di folder yang
    # sama dengan 2G/4G tanpa mengganggu klasifikasi mereka.
    try:
        csv_5g = app_gui.find_5g_csv(input_dir)
    except Exception:
        csv_5g = None

    paths = []
    if csvs.get("2g"):
        paths.append((csvs["2g"], "2G"))
    for p in csvs.get("4g", []):
        paths.append((p, "4G SF" if "_SF" in os.path.basename(p).upper() else "4G XL"))

    if not paths and not csv_5g:
        return rows, ["Tidak ada CSV 2G/4G/5G yang dikenali di folder ini."], "warn"

    periods, techs = {}, set()
    for path, tech in paths:
        try:
            sample = pd.read_csv(path, nrows=20, usecols=["Time"],
                                 encoding="utf-8", on_bad_lines="skip")
            period = app_gui.detect_period_type(sample, filename=path)
        except Exception:
            period = "UNKNOWN"
        name = os.path.basename(path)
        rows.append({"file": name, "tech": tech, "period": period,
                     "rows": _count_rows(path)})
        techs.add(tech)
        periods.setdefault(period, []).append(name)

    if csv_5g:
        rows.append({"file": os.path.basename(csv_5g), "tech": "5G",
                     "period": "—", "rows": _count_rows(csv_5g)})

    if len(periods) > 1:
        detail = " | ".join(f"{k}: {', '.join(v)}" for k, v in sorted(periods.items()))
        problems.append(
            "⚠ Folder memuat lebih dari satu periode. Data hourly akan "
            "kehilangan kolom Hour bila digabung dengan daily — pisahkan per "
            f"folder.\n    {detail}")
    if "4G XL" in techs and "4G SF" not in techs:
        problems.append(
            "⚠ Ada 4G XL tapi tidak ada 4G SF. Kalau request ini semestinya "
            "mencakup Smartfren, bagian SF-nya tertinggal.")
    if "4G SF" in techs and "4G XL" not in techs:
        problems.append("⚠ Ada 4G SF tapi tidak ada 4G XL.")
    if "2G" not in techs:
        problems.append("⚠ Tidak ada file 2G.")
    if not csv_5g:
        problems.append("⚠ Tidak ada file 5G terdeteksi di folder ini.")

    return rows, problems, ("warn" if problems else "ok")


# ════════════════════════════════════════════════════════════════════════════
#  Halaman
# ════════════════════════════════════════════════════════════════════════════


class LogDock(tk.Frame):
    """Satu panel log untuk SELURUH app, selalu terlihat.

    Sebelumnya tiap halaman punya panel log kecil sendiri yang isinya hilang
    begitu pindah tab. Untuk pekerjaan yang jalannya menit-menitan dan sering
    ditinggal, itu justru menyembunyikan hal yang paling perlu dilihat.

    Di sini semua halaman menulis ke tempat yang sama, riwayatnya bertahan
    lintas tab, bisa disaring per tingkat, disalin, dan disimpan.
    """

    TINGKAT = [("all", "semua"), ("warn", "warn+"), ("err", "error")]

    def __init__(self, master, app):
        super().__init__(master, bg=BG)
        self.app = app
        self.baris = []                 # (waktu, halaman, kind, teks)
        self.saring = "all"
        self.ikut = True                # auto-scroll
        self._n_digambar = 0            # sampai baris ke berapa sudah tergambar

        bar = tk.Frame(self, bg=BG_CARD, height=30)
        bar.pack(fill="x"); bar.pack_propagate(False)
        tk.Label(bar, text="LOG", bg=BG_CARD, fg=FG_DIM, font=F_SMALL_B,
                 anchor="w").pack(side="left", padx=(10, 14))
        self.tombol = {}
        for key, label in self.TINGKAT:
            b = tk.Label(bar, text=label, bg=BG_CARD,
                         fg=FG if key == "all" else FG_DIM, font=F_SMALL,
                         cursor="hand2", padx=8)
            b.pack(side="left")
            b.bind("<Button-1>", lambda e, k=key: self._saring(k))
            self.tombol[key] = b
        self.jml = tk.Label(bar, text="", bg=BG_CARD, fg=FG_DIM, font=F_SMALL)
        self.jml.pack(side="left", padx=14)
        for teks, aksi in (("bersihkan", self.bersihkan),
                           ("simpan", self._simpan),
                           ("salin", self._salin)):
            l = tk.Label(bar, text=teks, bg=BG_CARD, fg=FG_DIM, font=F_SMALL,
                         cursor="hand2", padx=8)
            l.pack(side="right")
            l.bind("<Button-1>", lambda e, a=aksi: a())
        self.tgl_ikut = tk.Label(bar, text="ikuti ✓", bg=BG_CARD, fg=FG,
                                 font=F_SMALL, cursor="hand2", padx=8)
        self.tgl_ikut.pack(side="right")
        self.tgl_ikut.bind("<Button-1>", lambda e: self._toggle_ikut())

        w = tk.Frame(self, bg=BORDER)
        w.pack(fill="both", expand=True)
        self.txt = tk.Text(w, bg=BG_LOG, fg=FG, font=F_LOG, relief="flat", bd=0,
                           wrap="none", height=12, insertbackground=FG)
        sy = ttk.Scrollbar(w, command=self.txt.yview)
        sx = ttk.Scrollbar(w, orient="horizontal", command=self.txt.xview)
        self.txt.config(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side="right", fill="y", padx=(0, 1), pady=1)
        sx.pack(side="bottom", fill="x", padx=1, pady=(0, 1))
        self.txt.pack(side="left", fill="both", expand=True, padx=(1, 0), pady=1)
        for tag, col in LOG_COLORS.items():
            self.txt.tag_config(tag, foreground=col)
        self.txt.tag_config("meta", foreground=FG_DIM)
        self.txt.config(state="disabled")

    # ── api ─────────────────────────────────────────────────────────────
    def tulis(self, teks, kind="info", halaman=""):
        for baris in str(teks).rstrip("\n").split("\n"):
            self.baris.append((datetime.now().strftime("%H:%M:%S"),
                               halaman, kind, baris))
        self._render_tambahan()

    def bersihkan(self):
        self.baris.clear()
        self.txt.config(state="normal"); self.txt.delete("1.0", "end")
        self.txt.config(state="disabled")
        self._hitung()

    # ── internal ────────────────────────────────────────────────────────
    def _lolos(self, kind):
        if self.saring == "all":
            return True
        if self.saring == "warn":
            return kind in ("warn", "err", "error")
        return kind in ("err", "error")

    def _render_tambahan(self):
        self.txt.config(state="normal")
        # hanya baris yang belum tergambar, supaya log panjang tidak digambar
        # ulang dari nol setiap ada satu baris baru
        for w, hal, kind, baris in self.baris[self._n_digambar:]:
            if not self._lolos(kind):
                continue
            self.txt.insert("end", f"{w} ", "meta")
            if hal:
                self.txt.insert("end", f"[{hal}] ", "meta")
            self.txt.insert("end", baris + "\n",
                            kind if kind in LOG_COLORS else "info")
        self._n_digambar = len(self.baris)
        self.txt.config(state="disabled")
        if self.ikut:
            self.txt.see("end")
        self._hitung()

    def _render_ulang(self):
        self.txt.config(state="normal"); self.txt.delete("1.0", "end")
        self.txt.config(state="disabled")
        self._n_digambar = 0
        self._render_tambahan()

    def _hitung(self):
        n_w = sum(1 for _, _, k, _ in self.baris if k == "warn")
        n_e = sum(1 for _, _, k, _ in self.baris if k in ("err", "error"))
        self.jml.config(text=f"{len(self.baris):,} baris  ·  {n_w} warn  ·  {n_e} error")

    def _saring(self, key):
        self.saring = key
        for k, b in self.tombol.items():
            b.config(fg=FG if k == key else FG_DIM)
        self._render_ulang()

    def _toggle_ikut(self):
        self.ikut = not self.ikut
        self.tgl_ikut.config(text="ikuti ✓" if self.ikut else "ikuti ✗",
                             fg=FG if self.ikut else FG_DIM)

    def _teks_polos(self):
        return "\n".join(
            f"{w}\t{hal}\t{k}\t{b}" for w, hal, k, b in self.baris
            if self._lolos(k))

    def _salin(self):
        try:
            self.app.clipboard_clear()
            self.app.clipboard_append(self._teks_polos())
            self.app.set_status("Log disalin")
        except Exception:
            pass

    def _simpan(self):
        try:
            f = filedialog.asksaveasfilename(
                defaultextension=".log",
                initialfile=f"rno_{datetime.now():%Y%m%d_%H%M%S}.log")
            if f:
                with open(f, "w", encoding="utf-8") as fh:
                    fh.write(self._teks_polos())
                self.app.set_status(f"Log disimpan: {os.path.basename(f)}")
        except Exception as e:
            self.app.set_status(f"Gagal menyimpan log: {e}")


class Page(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=BG)
        self.app = app

    def head(self, title, subtitle=None):
        """Judul saja secara default.

        Paragraf penjelas di tiap halaman ternyata lebih mengganggu daripada
        menolong: ia memakan ruang layar dan hanya dibaca sekali. Peringatan
        yang benar-benar perlu dibaca tetap muncul di MessageBox, dan itu
        muncul HANYA saat ada yang perlu diperhatikan.
        """
        tk.Label(self, text=title, bg=BG, fg=FG, font=F_TITLE,
                 anchor="w").pack(fill="x", pady=(0, 10 if not subtitle else 0))
        if subtitle:
            tk.Label(self, text=subtitle, bg=BG, fg=FG_DIM, font=F_SMALL,
                     anchor="w", justify="left",
                     wraplength=780).pack(fill="x", pady=(2, 10))


class DailyPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("Proses Harian")
        self.q = None
        self.running = False
        self.last_out = None
        self.results = {}

        setup = Card(self, padx=CARD_PAD, pady=10)
        setup.pack(fill="x")
        self.p_siteref = PathRow(setup.inner, "Cache siteref",
                                 app.prefs.get("siteref", ""),
                                 lambda v: app.save_pref("siteref", v), "file")
        self.p_siteref.pack(fill="x")
        self.p_input = PathRow(setup.inner, "Folder input",
                               app.prefs.get("input", ""), self._on_input)
        self.p_input.pack(fill="x")
        self.p_output = PathRow(setup.inner, "Folder output",
                                app.prefs.get("output", ""),
                                lambda v: app.save_pref("output", v))
        self.p_output.pack(fill="x")
        self.c_split = ChoiceRow(
            setup.inner, "Output 2G/4G",
            [("per_cluster", "satu file per cluster"),
             ("gabung", "semua cluster jadi satu file")],
            app.prefs.get("split_mode", "per_cluster"),
            lambda v: app.save_pref("split_mode", v))
        self.c_split.pack(fill="x")
        self.p_rinjani = PathRow(setup.inner, "Master Rinjani (5G)",
                                 app.prefs.get("rinjani", ""),
                                 lambda v: app.save_pref("rinjani", v), "file")
        self.p_rinjani.pack(fill="x")
        self.c_level = ChoiceRow(
            setup.inner, "Ekspor 5G",
            [("per_cluster", "per cluster"), ("per_area", "per area")],
            app.prefs.get("export_level", "per_cluster"),
            lambda v: app.save_pref("export_level", v), last=True)
        self.c_level.pack(fill="x")

        det = Card(self, title="Terdeteksi di folder input")
        det.pack(fill="x", pady=(12, 0))
        self._build_table(det.inner)
        self.msg = MessageBox(det.inner)
        self.msg.pack(fill="x")

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", pady=12)
        self.btn_run = Btn(bar, "Proses", self._run, primary=True, bg=BG)
        self.btn_run.pack(side="left")
        Btn(bar, "Periksa ulang", self._refresh, bg=BG).pack(side="left", padx=8)
        self.btn_open = Btn(bar, "Buka folder hasil", self._open_out, bg=BG)


        if self.p_input.value:
            self._refresh()
        else:
            self.msg.show("Pilih folder input untuk mulai.", "warn")

    # ── tabel ───────────────────────────────────────────────────────────
    def _build_table(self, parent):
        hdr = tk.Frame(parent, bg=BG_INPUT, height=ROW_H)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        for w, t, anc in ((COL_ROWS, "BARIS", "e"), (COL_PERIOD, "PERIODE", "w"),
                          (COL_TECH, "TEKNOLOGI", "w")):
            c = tk.Frame(hdr, bg=BG_INPUT, width=w)
            c.pack(side="right", fill="y"); c.pack_propagate(False)
            tk.Label(c, text=t, bg=BG_INPUT, fg=FG_DIM, font=F_SMALL_B, anchor=anc
                     ).pack(fill="both", expand=True,
                            padx=(0, CELL_PAD) if anc == "e" else 0)
        tk.Label(hdr, text="FILE", bg=BG_INPUT, fg=FG_DIM, font=F_SMALL_B,
                 anchor="w").pack(side="left", fill="both", expand=True,
                                  padx=(CELL_PAD, 0))
        self.tbody = tk.Frame(parent, bg=BG_CARD)
        self.tbody.pack(fill="x")

    def _add_row(self, r):
        row = tk.Frame(self.tbody, bg=BG_CARD, height=ROW_H)
        row.pack(fill="x"); row.pack_propagate(False)
        for w, t, anc in ((COL_ROWS, f"{r['rows']:,}" if r["rows"] >= 0 else "?", "e"),
                          (COL_PERIOD, r["period"], "w"),
                          (COL_TECH, r["tech"], "w")):
            c = tk.Frame(row, bg=BG_CARD, width=w)
            c.pack(side="right", fill="y"); c.pack_propagate(False)
            tk.Label(c, text=t, bg=BG_CARD, fg=FG_DIM, font=F_BODY, anchor=anc
                     ).pack(fill="both", expand=True,
                            padx=(0, CELL_PAD) if anc == "e" else 0)
        tk.Label(row, text=r["file"], bg=BG_CARD, fg=FG, font=F_BODY, anchor="w"
                 ).pack(side="left", fill="both", expand=True, padx=(CELL_PAD, 0))
        hline(self.tbody)

    # ── pra-terbang ─────────────────────────────────────────────────────
    def _on_input(self, v):
        self.app.save_pref("input", v)
        self._refresh()

    def _refresh(self):
        if self.running:
            return
        for w in self.tbody.winfo_children():
            w.destroy()
        self.msg.show("Memindai...", "ok")
        self.app.set_status("Memindai folder input...")
        self.update_idletasks()

        result = {}

        def work():
            try:
                result["v"] = preflight_scan(self.p_input.value)
            except Exception as e:
                result["v"] = ([], [f"Gagal memindai: {e}"], "err")
            self.after(0, done)

        def done():
            rows, problems, level = result["v"]
            for r in rows:
                self._add_row(r)
            self.msg.show(problems if problems else "✓ Siap diproses.", level)
            self.app.set_status("Siap")

        threading.Thread(target=work, daemon=True).start()

    # ── log ─────────────────────────────────────────────────────────────
    def _log(self, text, kind="info"):
        # Panel per halaman dihapus — semuanya menuju dok log global supaya
        # riwayatnya bertahan saat pindah tab.
        self.app.log(text, kind)

    # ── jalankan pipeline ───────────────────────────────────────────────
    def _run(self):
        if self.running:
            return
        cache, inp, out = (self.p_siteref.value, self.p_input.value,
                           self.p_output.value)
        missing = [n for n, v in (("Cache siteref", cache), ("Folder input", inp),
                                  ("Folder output", out)) if not v]
        if missing:
            self.msg.show(f"⚠ Belum dipilih: {', '.join(missing)}.", "warn")
            return
        if not os.path.isfile(cache):
            self.msg.show(f"⚠ Cache siteref tidak ditemukan: {cache}", "err")
            return

        try:
            csv_5g = app_gui.find_5g_csv(inp)
        except Exception:
            csv_5g = None
        rinjani = self.p_rinjani.value
        if csv_5g and not rinjani:
            self.msg.show(["⚠ Ada file 5G di folder input tapi master Rinjani "
                           "belum dipilih.",
                           "    2G/4G tetap akan diproses; 5G dilewati."], "warn")
        if csv_5g and rinjani and not os.path.isfile(rinjani):
            self.msg.show(f"⚠ Master Rinjani tidak ditemukan: {rinjani}", "err")
            return

        # Log TIDAK dibersihkan tiap run — riwayat antar run justru yang
        # paling sering dibutuhkan saat membandingkan hasil.
        self.app.log("─" * 60, "dim")
        self.btn_open.pack_forget()
        self.running = True
        self.results = {}
        self.btn_run.enable(False)
        self.btn_run.set_text("Memproses...")
        self.q = queue.Queue()
        self.app.set_progress(0, "Memulai...")

        threading.Thread(
            target=self._worker,
            args=(cache, inp, out, csv_5g, rinjani, self.c_level.value,
                  self.c_split.value == "gabung"),
            daemon=True).start()
        self.after(100, self._poll)

    def _worker(self, cache, inp, out, csv_5g, rinjani, level, gabung):
        """Jalankan kedua pipeline berurutan di satu thread.

        Sengaja INDEPENDEN: kegagalan 2G/4G tidak membatalkan 5G, dan
        sebaliknya. Masing-masing melaporkan hasilnya sendiri, lalu satu pesan
        'all_done' menutup keseluruhan.
        """
        try:
            mode = ("semua cluster jadi satu file" if gabung
                    else "satu file per cluster")
            self.q.put({"type": "log", "kind": "info",
                        "text": f"━━ 2G / 4G ━━  ({mode})"})
            app_gui.run_processing(
                cache_path=cache, input_dir=inp, output_dir=out,
                msg_queue=self.q,
                date_mode="No Split / Keep Full Input Range",
                no_split=gabung, siteref_mode="snapshot")
        except Exception as e:
            self.q.put({"type": "error",
                        "text": f"{e}\n\n{traceback.format_exc()}"})

        if csv_5g and rinjani:
            try:
                app_gui.run_5g_processing(
                    csv_path_or_list=csv_5g, rinjani_path=rinjani,
                    output_dir=out, export_level=level, msg_queue=self.q)
            except Exception as e:
                self.q.put({"type": "5g_error",
                            "text": f"{e}\n\n{traceback.format_exc()}"})
        elif csv_5g:
            self.q.put({"type": "log", "kind": "warn",
                        "text": "5G dilewati — master Rinjani belum dipilih."})
        else:
            self.q.put({"type": "log", "kind": "dim",
                        "text": "Tidak ada file 5G di folder input — 5G dilewati."})

        self.q.put({"type": "all_done"})

    def _poll(self):
        """Baca antrean kedua pipeline.

        run_processing mengirim : log, progress, job_done, total_jobs, done, error
        run_5g_processing kirim : log, 5g_done, 5g_error
        'all_done' adalah pesan sintetis dari _worker, penanda keseluruhan usai.
        """
        try:
            while True:
                m = self.q.get_nowait()
                t = m.get("type")
                if t == "log":
                    self._log(m.get("text", ""), m.get("kind", "info"))
                elif t == "progress":
                    self.app.set_progress(m.get("pct", 0), m.get("label", ""))
                elif t == "total_jobs":
                    self._log(f"  {m.get('count', 0)} job akan dikerjakan.", "dim")
                elif t == "job_done":
                    self._log(f"  {'✓' if m.get('ok') else '✗'} {m.get('label','')}",
                              "ok" if m.get("ok") else "warn")
                elif t == "done":
                    self.results["24g"] = m
                    self._log(f"\n2G/4G selesai dalam {m.get('elapsed', 0):.1f} detik.",
                              "ok")
                    if m.get("summary"):
                        self._log(str(m["summary"]), "dim")
                elif t == "error":
                    self.results["24g_err"] = m.get("text", "")
                    self._log("\n2G/4G GAGAL:\n" + m.get("text", ""), "err")
                elif t == "5g_done":
                    self.results["5g"] = m
                    self._log("\n5G selesai.", "ok")
                    if m.get("report"):
                        self._log(str(m["report"]), "dim")
                elif t == "5g_error":
                    self.results["5g_err"] = m.get("text", "")
                    self._log("\n5G GAGAL:\n" + m.get("text", ""), "err")
                elif t == "all_done":
                    self._finish(); return
        except queue.Empty:
            pass
        if self.running:
            self.after(100, self._poll)

    def _finish(self):
        self.running = False
        self.btn_run.enable(True); self.btn_run.set_text("Proses")
        r = self.results
        lines, level = [], "ok"

        if "24g" in r:
            m = r["24g"]
            lines.append(f"✓ 2G/4G selesai dalam {m.get('elapsed', 0):.1f} detik.")
            self.last_out = m.get("out_dir") or self.last_out
            if m.get("out_dir"):
                lines.append(f"    Hasil: {m['out_dir']}")
            for label, key in (("Laporan kelengkapan", "comp_path"),
                               ("MOEntity tak cocok", "unmatch_path")):
                if m.get(key):
                    lines.append(f"    {label}: {os.path.basename(m[key])}")
        elif "24g_err" in r:
            lines.append("✗ 2G/4G gagal — lihat panel LOG.")
            level = "err"

        if "5g" in r:
            lines.append("✓ 5G selesai.")
            self.last_out = self.last_out or r["5g"].get("out_dir")
        elif "5g_err" in r:
            lines.append("✗ 5G gagal — lihat panel LOG.")
            level = "err"

        if not lines:
            lines, level = ["Tidak ada yang diproses."], "warn"
        elif level != "err" and ("24g_err" in r or "5g_err" in r):
            level = "warn"

        self.app.set_progress(100 if level != "err" else 0,
                              "Selesai" if level != "err" else "Gagal")
        if self.last_out and os.path.isdir(self.last_out):
            self.btn_open.pack(side="left", padx=8)
        self.msg.show(lines, level)
        self.app.set_status("Selesai" if level != "err" else "Gagal")

    def _open_out(self):
        if not self.last_out or not os.path.isdir(self.last_out):
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.last_out)          # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", self.last_out])
            else:
                subprocess.Popen(["xdg-open", self.last_out])
        except Exception as e:
            self._log(f"Tidak bisa membuka folder: {e}", "warn")


class RequestPage(Page):
    """Alur ad-hoc RNO. generate_tql() sudah tersambung penuh."""

    STEPS = [("Daftar site dari RNO", True),
             ("Generate TQL (2G / 4G XL / 4G SF)", True),
             ("Tempel TQL ke PMOWS, atur waktu, download", False),
             ("Proses lewat gRawDataTools", False),
             ("Proses di sini", True)]

    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("Request RNO")
        self.vars = []
        card = Card(self); card.pack(fill="x")
        for i, (text, in_app) in enumerate(self.STEPS, 1):
            row = tk.Frame(card.inner, bg=BG_CARD, height=ROW_H)
            row.pack(fill="x"); row.pack_propagate(False)
            v = tk.IntVar(); self.vars.append(v)
            tk.Checkbutton(row, variable=v, bg=BG_CARD, fg=FG, bd=0,
                           selectcolor=BG_INPUT, activebackground=BG_CARD,
                           highlightthickness=0, command=self._sync).pack(side="left")
            tk.Label(row, text=f"{i}.", bg=BG_CARD, fg=FG_DIM, font=F_BODY,
                     width=3, anchor="w").pack(side="left")
            tag = tk.Frame(row, bg=TAG_APP if in_app else TAG_MAN)
            tag.pack(side="right", padx=(8, 0))
            tk.Label(tag, text="di app" if in_app else "manual / di luar app",
                     bg=BG_CARD, fg=ACCENT if in_app else WARN, font=F_TAG,
                     padx=8, pady=3).pack(padx=1, pady=1)
            tk.Label(row, text=text, bg=BG_CARD, fg=FG, font=F_BODY, anchor="w"
                     ).pack(side="left", fill="both", expand=True)
            if i < len(self.STEPS):
                hline(card.inner)

        sites = Card(self, title="Daftar site (satu per baris)")
        sites.pack(fill="x", pady=(12, 0))
        self.sites = tk.Text(sites.inner, bg=BG_INPUT, fg=FG, font=F_LOG,
                             relief="flat", bd=0, height=4, insertbackground=FG,
                             highlightbackground=BORDER, highlightthickness=1)
        self.sites.pack(fill="x")

        bar = tk.Frame(self, bg=BG); bar.pack(fill="x", pady=(12, 0))
        self.btn_tql = Btn(bar, "Generate TQL", self._tql, primary=True, bg=BG)
        self.btn_tql.pack(side="left")
        self.hint = tk.Label(bar, text="", bg=BG, fg=FG_DIM, font=F_BODY)
        self.hint.pack(side="left", padx=12)

        self.result = ScrollArea(self, bg=BG)
        self.result.pack(fill="both", expand=True, pady=(12, 0))

    def _sync(self):
        done = sum(v.get() for v in self.vars)
        self.app.set_status(f"Request: {done}/{len(self.STEPS)} langkah selesai")

    # ── TQL ─────────────────────────────────────────────────────────────
    def _tql(self):
        raw = self.sites.get("1.0", "end").strip()
        site_list = [s.strip() for s in raw.replace(",", "\n").splitlines() if s.strip()]
        if not site_list:
            self.hint.config(text="Daftar site masih kosong.", fg=WARN)
            return
        cache = self.app.prefs.get("siteref", "")
        if not cache or not os.path.isfile(cache):
            self.hint.config(
                text="Cache siteref belum dipilih — set di tab Harian.", fg=WARN)
            return

        self.hint.config(text=f"Memproses {len(site_list)} site...", fg=FG_DIM)
        self.btn_tql.enable(False)
        self.update_idletasks()

        box = {}

        def work():
            try:
                box["r"] = app_gui.generate_tql(sites=site_list, cache_path=cache)
            except Exception as e:
                box["e"] = f"{e}\n\n{traceback.format_exc()}"
            self.after(0, show)

        def show():
            self.btn_tql.enable(True)
            self.result.clear()
            if "e" in box:
                self.hint.config(text="Gagal — lihat pesan di bawah.", fg=ERR)
                self._block("Error", box["e"], mono=True)
                return
            r = box["r"]
            matched = len(r.get("sites_matched", []))
            unmatched = r.get("sites_unmatched", []) or []

            # Saring sebelum ditampilkan. No-op kalau patch_01 sudah terpasang.
            sf_tql, n_sf, buang_xl = split_sf_tql(r.get("tql_4g_sf", ""))
            xl_tql, n_xl, buang_bad = clean_xl_tql(r.get("tql_4g_xl", ""))
            r["tql_4g_sf"], r["tql_4g_xl"] = sf_tql, xl_tql
            self.hint.config(
                text=(f"{matched}/{r.get('sites_requested', 0)} site cocok  ·  "
                      f"{n_xl} base ID XL  ·  {n_sf} sel SF"), fg=FG_DIM)

            notes = []
            if buang_xl:
                notes.append(
                    f"⚠ {len(buang_xl)} nama sel format XL dibuang dari TQL SF "
                    f"oleh UI (mis. {', '.join(buang_xl[:3])}"
                    + (" ..." if len(buang_xl) > 3 else "") + ").\n"
                    "    Ini gejala patches/patch_01_tql_sf_xl.py BELUM terpasang "
                    "di app_gui.py. TQL di bawah sudah bersih, tapi tab 2 di app "
                    "lama masih menghasilkan yang tercampur.")
            if buang_bad:
                notes.append(
                    f"⚠ {len(buang_bad)} base ID tak berbentuk dibuang dari TQL XL "
                    f"(mis. {', '.join(buang_bad[:3])}).")
            if unmatched:
                notes.append("⚠ Tidak ditemukan di siteref: "
                             + ", ".join(unmatched[:12])
                             + (" ..." if len(unmatched) > 12 else ""))
            # Peringatan dari patch_01 (site XL tanpa padanan SF) ikut lewat sini.
            # Peringatan diringkas untuk layar, rinciannya utuh ke dok log.
            ringkas, semua = ringkas_peringatan(r.get("warnings"))
            for w in ringkas:
                notes.append("⚠ " + w)
            for w in semua:
                self.app.log(str(w), "warn", "Request")
            if semua:
                self.app.log(f"total {len(semua):,} peringatan dari generate_tql",
                             "dim", "Request")
            if not r.get("tql_4g_sf"):
                notes.append("⚠ TQL 4G SF kosong. Kalau request ini semestinya "
                             "mencakup Smartfren, jangan lanjut ke PMOWS dulu.")
            if notes:
                self._notes(notes)

            # Empat pilihan: 2G by MSC, 2G by Cell, 4G XL, 4G SF.
            cache = self.app.prefs.get("siteref", "")
            tql2c, n2c, tanpa2g = build_2g_cell_tql(
                cache, r.get("sites_matched", []) or [])
            if tanpa2g:
                notes.append(f"⚠ {len(tanpa2g)} site tidak punya sel 2G di "
                             f"siteref: {', '.join(tanpa2g[:6])}"
                             + (" ..." if len(tanpa2g) > 6 else ""))
            self.hint.config(
                text=(f"{matched}/{r.get('sites_requested', 0)} site cocok  ·  "
                      f"{n_xl} base ID XL  ·  {n_sf} sel SF  ·  {n2c} sel 2G"),
                fg=FG_DIM)
            for title, val in (("2G — by MSC", r.get("tql_2g", "")),
                               ("2G — by Cell", tql2c),
                               ("4G XL", r.get("tql_4g_xl", "")),
                               ("4G SF", r.get("tql_4g_sf", ""))):
                self._block(title, val, mono=True)

        threading.Thread(target=work, daemon=True).start()

    def _notes(self, lines):
        f = tk.Frame(self.result.inner, bg=WARN_BG, highlightbackground=WARN_BD,
                     highlightcolor=WARN_BD, highlightthickness=1, bd=0)
        f.pack(fill="x", pady=(0, 8))
        tk.Label(f, text="\n".join(lines), bg=WARN_BG, fg=WARN, font=F_BODY,
                 anchor="w", justify="left", wraplength=720).pack(
                     fill="x", padx=12, pady=10)

    def _block(self, title, text, mono=False):
        """Satu blok hasil dengan tautan salin sendiri.

        Tiga blok terpisah, bukan satu kotak gabungan — karena tiap teknologi
        ditempel ke template PMOWS yang berbeda, satu per satu.
        """
        c = Card(self.result.inner, padx=CARD_PAD, pady=12)
        c.pack(fill="x", pady=(0, 8))
        head = tk.Frame(c.inner, bg=BG_CARD)
        head.pack(fill="x", pady=(0, 6))
        tk.Label(head, text=title, bg=BG_CARD, fg=FG if text else FG_DIM,
                 font=F_CARD, anchor="w").pack(side="left")
        tampil, dipotong, n_entri = potong_pratinjau(text)
        if text:
            lk = tk.Label(head, text="salin", bg=BG_CARD, fg=ACCENT, font=F_BODY,
                          cursor="hand2")
            lk.pack(side="right")
            # Yang disalin SELALU teks penuh, bukan pratinjaunya.
            lk.bind("<Button-1>", lambda e, t=text, l=lk: self._copy(t, l))
            sv = tk.Label(head, text="simpan", bg=BG_CARD, fg=ACCENT,
                          font=F_BODY, cursor="hand2")
            sv.pack(side="right", padx=(0, 12))
            sv.bind("<Button-1>",
                    lambda e, t=text, j=title: self._simpan_tql(t, j))
            info = f"{n_entri:,} entri · {len(text):,} karakter"
            if dipotong:
                info += "  ·  ditampilkan sebagian"
            tk.Label(head, text=info, bg=BG_CARD, fg=FG_DIM,
                     font=F_SMALL).pack(side="right", padx=12)

        t = tk.Text(c.inner, bg=BG_LOG, fg=FG if text else FG_DIM,
                    font=F_LOG if mono else F_BODY, relief="flat", bd=0,
                    height=4, wrap="word", highlightbackground=BORDER,
                    highlightthickness=1)
        t.insert("1.0", tampil or "(kosong)")
        t.config(state="disabled")
        t.pack(fill="x")
        if dipotong:
            tk.Label(c.inner,
                     text=("Terlalu panjang untuk ditampilkan utuh — pakai "
                           "Salin atau Simpan untuk mendapatkan seluruhnya. "
                           "Ingat batas PMOWS 64 entity filter per query."),
                     bg=BG_CARD, fg=WARN, font=F_SMALL, anchor="w",
                     justify="left", wraplength=700).pack(fill="x", pady=(4, 0))

    def _simpan_tql(self, text, judul):
        nama = re.sub(r"[^A-Za-z0-9]+", "_", judul).strip("_")
        f = filedialog.asksaveasfilename(
            defaultextension=".txt",
            initialfile=f"TQL_{nama}_{datetime.now():%Y%m%d_%H%M%S}.txt")
        if not f:
            return
        try:
            with open(f, "w", encoding="utf-8") as fh:
                fh.write(text)
            self.app.log(f"TQL {judul} disimpan: {os.path.basename(f)}", "ok")
            self.app.set_status(f"Disimpan: {os.path.basename(f)}")
        except Exception as e:
            self.app.log(f"Gagal menyimpan TQL: {e}", "err")

    def _copy(self, text, lbl):
        self.clipboard_clear()
        self.clipboard_append(text)
        lbl.config(text="tersalin ✓")
        self.after(1400, lambda: lbl.config(text="salin"))



# ════════════════════════════════════════════════════════════════════════════
#  Bangun SiteRef — satu tombol, tapi BERTANYA saat ambigu
# ════════════════════════════════════════════════════════════════════════════

# Pola nama file yang dicari builder v11 (disalin dari detect_files()).
SOURCE_PATTERNS = {
    "4g_gcell": ([["4G", "GCELL"], ["4GGCELL"], ["4G_GCELL"]], "4G GCell"),
    "2g_gcell": ([["2G", "GCELL"], ["2G_GCELL"]],              "2G GCell"),
    "ep_jabo":  ([["EP JABO", "COMPLETE"], ["EP JABO"], ["COMPLETE ALL MONTH"]],
                 "EP JABO"),
    "pairing":  ([["PAIRING JABO", "SITELIST_ISD"], ["PAIRING JABO"]],
                 "Pairing JABO"),
}
SEQ_HINTS = ("NEWXLID", "NEW XL ID", "KEEP/DROP", "EXISTING VENDOR",
             "FINAL VENDOR", "SITE SEQUENCE", "SITE ID XL")


def detect_sources(folder):
    """Kembalikan {key: [path, ...]}. SEMUA yang cocok, bukan cuma yang pertama.

    Builder memakai yang pertama secara alfabet ketika ada lebih dari satu —
    itulah yang membuatnya diam-diam memakai GCell September 2025. Di sini
    semuanya dikembalikan supaya bisa DITANYAKAN, bukan ditebak.
    """
    out = {k: [] for k in SOURCE_PATTERNS}
    if not folder or not os.path.isdir(folder):
        return out
    for name in sorted(os.listdir(folder)):
        path = os.path.join(folder, name)
        if not os.path.isfile(path):
            continue
        up = name.upper()
        for key, (groups, _) in SOURCE_PATTERNS.items():
            if any(all(tok in up for tok in grp) for grp in groups):
                out[key].append(path)
                break
    return out


def _ep_has_sequence_unused(path):
    """(punya_sheet_sequence, daftar_sheet). Kegagalan dianggap 'tidak tahu'."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = list(wb.sheetnames)
        for sh in names:
            ws = wb[sh]
            hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
            cu = {str(c).upper().strip() for c in (hdr or []) if c}
            if len(cu & set(SEQ_HINTS)) >= 2:
                wb.close()
                return True, names
        wb.close()
        return False, names
    except Exception:
        return None, []



def find_rinjani(folder):
    """Cari file Rinjani di dalam folder reference, termasuk subfolder.

    Di folder reference nyata ia berada di object_groups(5G)/ — lokasi yang
    tidak intuitif untuk sumber sequence MOCN, jadi pencariannya rekursif.
    """
    if not folder or not os.path.isdir(folder):
        return None
    for root, _dirs, files in os.walk(folder):
        for f in files:
            if "rinjani" in f.lower() and f.lower().endswith((".xlsx", ".xlsm")):
                return os.path.join(root, f)
    return None


def load_seq_builder():
    """Muat tools/make_sequence_sheet.py — jangan salin logikanya ke sini.

    Peta kolom Rinjani -> nama yang dicari builder hanya boleh hidup di SATU
    tempat. Menyalinnya ke UI berarti menambah salinan kelima dari kosakata
    yang sama, persis penyakit yang sedang dibereskan di proyek ini.
    """
    import importlib.util
    here = os.path.dirname(os.path.abspath(__file__))
    for cand in (os.path.join(here, "tools", "make_sequence_sheet.py"),
                 os.path.join(here, "make_sequence_sheet.py")):
        if os.path.isfile(cand):
            spec = importlib.util.spec_from_file_location("mkseq", cand)
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return mod
    return None


def workbook_has_sequence(path):
    """(punya, daftar_sheet). None berarti file tidak terbaca."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = list(wb.sheetnames)
        for sh in names:
            hdr = next(wb[sh].iter_rows(min_row=1, max_row=1, values_only=True), None)
            cu = {str(c).upper().strip() for c in (hdr or []) if c}
            if len(cu & set(SEQ_HINTS)) >= 2:
                wb.close()
                return True, names
        wb.close()
        return False, names
    except Exception:
        return None, []



def load_builder_module(path):
    """Impor script builder v11 supaya predikat klasifikasinya bisa DIPINJAM.

    is_pairing_sheet_by_cols() dan is_sequence_sheet_by_cols() adalah milik
    builder. Menyalinnya ke sini berarti dua definisi untuk aturan yang sama,
    dan suatu saat keduanya akan berbeda tanpa ada yang sadar. Meminjam
    berarti tab ini selalu cocok dengan versi builder yang sedang dipakai.
    """
    if not path or not os.path.isfile(path):
        return None
    try:
        import importlib.util
        spec = importlib.util.spec_from_file_location("builder_v11", path)
        mod = importlib.util.module_from_spec(spec)
        sys.modules["builder_v11"] = mod
        spec.loader.exec_module(mod)          # aman: main() dijaga __main__
        return mod
    except Exception:
        return None


def inspect_pairing_sheets(builder, path):
    """[(nama_sheet, peran)] memakai klasifikasi builder sendiri.

    peran: 'pairing' | 'sequence' | '' (tidak dipakai builder)
    """
    if builder is None or not path:
        return []
    try:
        out = []
        for sh in builder.inspect_sheets(Path(path)):
            role = ""
            try:
                cols = builder.sheet_columns_quick(Path(path), sh)
                if builder.is_pairing_sheet_by_cols(cols):
                    role = "pairing"
                elif builder.is_sequence_sheet_by_cols(cols):
                    role = "sequence"
            except Exception:
                pass
            out.append((sh, role))
        return out
    except Exception:
        return []



class SiteRequestPage(Page):
    """Site by Request — permintaan ad-hoc lintas cluster.

    Membungkus app_gui.run_site_request_processing() apa adanya (tidak ada
    logika pemrosesan yang disalin ulang), tapi menambahkan empat pemeriksaan
    yang tidak dimiliki tab lama:

      1. campur periode di folder input        (lewat preflight_scan)
      2. Operator vs nama file                 (cek_operator_vs_namafile)
      3. baris MOEntity yatim di paste         (parse_mapping_with_warnings)
      4. peringatan nama file memakai tanggal RUN, bukan rentang data —
         dua run di hari yang sama dengan label sama akan saling menimpa
    """

    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("Site by Request")
        self.running = False
        self.mapping = {}

        setup = Card(self, padx=CARD_PAD, pady=10)
        setup.pack(fill="x")
        self.p_siteref = PathRow(setup.inner, "Cache siteref",
                                 app.prefs.get("siteref", ""),
                                 lambda v: app.save_pref("siteref", v), "file")
        self.p_siteref.pack(fill="x")
        self.p_input = PathRow(setup.inner, "Folder input",
                               app.prefs.get("sbr_input", ""),
                               self._on_input)
        self.p_input.pack(fill="x")
        self.p_output = PathRow(setup.inner, "Folder output",
                                app.prefs.get("sbr_output", ""),
                                lambda v: app.save_pref("sbr_output", v),
                                last=True)
        self.p_output.pack(fill="x")

        lab = Card(self, padx=CARD_PAD, pady=10)
        lab.pack(fill="x", pady=(12, 0))
        row = tk.Frame(lab.inner, bg=BG_CARD, height=ROW_H)
        row.pack(fill="x"); row.pack_propagate(False)
        lw = tk.Frame(row, bg=BG_CARD, width=LBL_W)
        lw.pack(side="left", fill="y"); lw.pack_propagate(False)
        tk.Label(lw, text="Label request", bg=BG_CARD, fg=FG, font=F_BODY,
                 anchor="w").pack(fill="both", expand=True)
        self.e_label = tk.Entry(row, bg=BG_INPUT, fg=FG, font=F_BODY,
                                relief="flat", bd=0, insertbackground=FG,
                                highlightthickness=1,
                                highlightbackground=BORDER, highlightcolor=BORDER)
        self.e_label.insert(0, app.prefs.get("sbr_label", "SiteRequest"))
        self.e_label.pack(side="left", fill="both", expand=True, pady=4)

        paste = Card(self, title="Daftar site & MOEntity")
        paste.pack(fill="both", expand=True, pady=(12, 0))
        tk.Label(paste.inner, text="site  →  MOEntity-nya  →  site berikutnya",
                 bg=BG_CARD, fg=FG_DIM, font=F_SMALL,
                 anchor="w").pack(fill="x", pady=(0, 6))
        wrap = tk.Frame(paste.inner, bg=BORDER)
        wrap.pack(fill="both", expand=True)
        self.paste = tk.Text(wrap, bg=BG_INPUT, fg=FG, font=F_LOG, relief="flat",
                             bd=0, height=7, wrap="none", insertbackground=FG)
        self.paste.pack(fill="both", expand=True, padx=1, pady=1)
        self.msg = MessageBox(paste.inner)
        self.msg.pack(fill="x")

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", pady=12)
        self.btn = Btn(bar, "Proses", self._run, primary=True, bg=BG)
        self.btn.pack(side="left")
        Btn(bar, "Periksa", self._refresh, bg=BG).pack(side="left", padx=8)
        self.hint = tk.Label(bar, text="", bg=BG, fg=FG_DIM, font=F_SMALL)
        self.hint.pack(side="left", padx=12)


        self.q = queue.Queue()

    def _on_input(self, v):
        self.app.save_pref("sbr_input", v)
        self._refresh()

    # ── pra-terbang ─────────────────────────────────────────────────────
    def _refresh(self):
        if self.running:
            return
        teks = self.paste.get("1.0", "end")
        self.mapping, yatim = parse_mapping_with_warnings(teks)
        n_site = len(set(self.mapping.values()))
        self.hint.config(text=f"{len(self.mapping):,} MOEntity  ·  {n_site} site")

        masalah, level = [], "ok"
        if yatim:
            masalah.append(
                f"⚠ {len(yatim)} baris DIABAIKAN karena berada sebelum header "
                f"site pertama: {', '.join(yatim[:4])}"
                + (" ..." if len(yatim) > 4 else "")
                + "\n    Urutannya harus: baris site dulu, baru MOEntity-nya.")
            level = "warn"
        elif not self.mapping:
            masalah.append("Belum ada mapping. Tanpa itu, baris 4G XL yang tidak "
                           "dikenali siteref akan dibiarkan kosong — sama seperti "
                           "tab Harian.")

        rows, prob, lv = preflight_scan(self.p_input.value)
        for r in rows:
            masalah.append(f"  {r['file']} — {r['tech']}, {r['period']}, "
                           f"{r['rows']:,} baris")
        masalah.extend(prob)
        if lv == "err" or level == "err":
            level = "err"
        elif lv == "warn":
            level = "warn"

        try:
            csvs = app_gui.find_csvs(self.p_input.value)
            for m in cek_operator_vs_namafile(csvs.get("4g", [])):
                masalah.append(m)
                level = "warn" if level != "err" else "err"
        except Exception:
            pass

        masalah.append(
            "Catatan: nama file output memakai TANGGAL RUN, bukan rentang data. "
            "Dua proses di hari yang sama dengan label sama akan saling menimpa "
            "— bedakan labelnya.")
        self.msg.show(masalah, level)

    def _log(self, text, kind="info"):
        # Panel per halaman dihapus — semuanya menuju dok log global supaya
        # riwayatnya bertahan saat pindah tab.
        self.app.log(text, kind)

    # ── jalankan ────────────────────────────────────────────────────────
    def _run(self):
        if self.running:
            return
        self._refresh()
        cache = self.p_siteref.value
        inp, out = self.p_input.value, self.p_output.value
        label = self.e_label.get().strip() or "SiteRequest"
        self.app.save_pref("sbr_label", label)

        if not cache or not os.path.isfile(cache):
            self.msg.show("⚠ Cache siteref tidak ditemukan.", "warn"); return
        if not inp or not os.path.isdir(inp):
            self.msg.show("⚠ Folder input tidak ditemukan.", "warn"); return
        if not out:
            self.msg.show("⚠ Folder output belum dipilih.", "warn"); return

        # Log TIDAK dibersihkan tiap run — riwayat antar run justru yang
        # paling sering dibutuhkan saat membandingkan hasil.
        self.app.log("─" * 60, "dim")
        self.running = True
        self.btn.enable(False); self.btn.set_text("Memproses...")
        self.app.set_progress(5, "Menyiapkan...")
        threading.Thread(target=self._worker,
                         args=(cache, inp, out, label, dict(self.mapping)),
                         daemon=True).start()
        self.after(0, self._poll)

    def _worker(self, cache, inp, out, label, mapping):
        try:
            app_gui.run_site_request_processing(
                cache_path=cache, input_dir=inp, output_dir=out,
                msg_queue=self.q, request_label=label,
                moentity_site_map=mapping)
        except Exception as exc:
            pesan = f"{type(exc).__name__}: {exc}"
            self.q.put({"type": "error", "text": pesan})

    def _poll(self):
        selesai = False
        try:
            while True:
                m = self.q.get_nowait()
                t = m.get("type")
                if t == "log":
                    self._log(m.get("text", ""), m.get("kind", "info"))
                elif t == "progress":
                    self.app.set_progress(m.get("pct", 0), m.get("label", ""))
                elif t == "error":
                    self._log(m.get("text", "").splitlines()[0], "err")
                    self.msg.show("✗ " + m.get("text", "").splitlines()[0], "err")
                    selesai = True
                elif t == "done":
                    ring = m.get("summary") or []
                    detail = "  ·  ".join(f"{x.get('type')} {x.get('rows', 0):,} baris"
                                          for x in ring) or "tidak ada output"
                    self.msg.show(f"✓ Selesai — {detail}", "ok")
                    selesai = True
        except queue.Empty:
            pass
        if selesai:
            self.running = False
            self.btn.enable(True); self.btn.set_text("Proses")
            self.app.set_progress(100, "Selesai")
            self.app.set_status("Selesai")
        else:
            self.after(120, self._poll)


class BuildPage(Page):
    """Bangun siteref: deteksi -> tanya kalau ambigu -> build -> validasi."""

    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("Bangun SiteRef")
        self.running = False
        self.choice = {}

        setup = Card(self, padx=CARD_PAD, pady=10)
        setup.pack(fill="x")
        self.p_ref = PathRow(setup.inner, "Folder reference",
                             app.prefs.get("ref_dir", ""), self._on_ref)
        self.p_ref.pack(fill="x")
        self.p_out = PathRow(setup.inner, "Folder output",
                             app.prefs.get("build_out", ""),
                             lambda v: app.save_pref("build_out", v))
        self.p_out.pack(fill="x")
        self.p_builder = PathRow(setup.inner, "Script builder",
                                 app.prefs.get("builder", ""),
                                 lambda v: app.save_pref("builder", v), "file")
        self.p_builder.pack(fill="x")
        self.p_rinjani = PathRow(setup.inner, "Master Rinjani",
                                 app.prefs.get("rinjani_master", ""),
                                 lambda v: app.save_pref("rinjani_master", v),
                                 "file")
        self.p_rinjani.pack(fill="x")
        # Sebelumnya --all-clusters ditanam mati, sehingga hasilnya ~975rb baris
        # dan separuhnya tanpa cluster. Default sekarang mengikuti perilaku
        # run manual: hanya core cluster.
        self.c_filter = ChoiceRow(
            setup.inner, "Cluster",
            [("core", "core cluster saja"), ("all", "semua cluster")],
            app.prefs.get("cluster_filter", "core"),
            lambda v: app.save_pref("cluster_filter", v), last=True)
        self.c_filter.pack(fill="x")

        det = Card(self, title="Sumber terdeteksi")
        det.pack(fill="x", pady=(12, 0))
        self.srcbox = tk.Frame(det.inner, bg=BG_CARD)
        self.srcbox.pack(fill="x")
        self.msg = MessageBox(det.inner)
        self.msg.pack(fill="x")

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", pady=12)
        self.btn = Btn(bar, "Bangun SiteRef", self._run, primary=True, bg=BG)
        self.btn.pack(side="left")
        Btn(bar, "Periksa ulang", self._refresh, bg=BG).pack(side="left", padx=8)


        if self.p_ref.value:
            self._refresh()

    # ── deteksi ─────────────────────────────────────────────────────────
    def _on_ref(self, v):
        self.app.save_pref("ref_dir", v)
        self._refresh()

    def _refresh(self):
        if self.running:
            return
        for w in self.srcbox.winfo_children():
            w.destroy()
        found = detect_sources(self.p_ref.value)
        self.choice = {}
        problems, level = [], "ok"

        for key, (_, label) in SOURCE_PATTERNS.items():
            paths = found[key]
            row = tk.Frame(self.srcbox, bg=BG_CARD, height=ROW_H)
            row.pack(fill="x"); row.pack_propagate(False)
            lw = tk.Frame(row, bg=BG_CARD, width=LBL_W)
            lw.pack(side="left", fill="y"); lw.pack_propagate(False)
            tk.Label(lw, text=label, bg=BG_CARD, fg=FG, font=F_BODY,
                     anchor="w").pack(fill="both", expand=True)

            if not paths:
                tk.Label(row, text="— tidak ketemu —", bg=BG_CARD, fg=ERR,
                         font=F_BODY, anchor="w").pack(side="left", fill="both",
                                                        expand=True)
                problems.append(f"✗ {label} tidak ada di folder ini.")
                level = "err"
            elif len(paths) == 1:
                self.choice[key] = paths[0]
                tk.Label(row, text=os.path.basename(paths[0]), bg=BG_CARD,
                         fg=FG_DIM, font=F_BODY, anchor="w").pack(
                             side="left", fill="both", expand=True)
            else:
                # AMBIGU — tampilkan pilihan, jangan pilih sendiri.
                var = tk.StringVar(value="")
                self.choice[key] = None
                holder = tk.Frame(row, bg=BG_CARD)
                holder.pack(side="left", fill="both", expand=True)
                for p in paths:
                    mtime = datetime.fromtimestamp(os.path.getmtime(p))
                    tk.Radiobutton(
                        holder, text=f"{os.path.basename(p)}  ({mtime:%d %b %Y})",
                        variable=var, value=p, bg=BG_CARD, fg=FG, font=F_SMALL,
                        selectcolor=BG_INPUT, activebackground=BG_CARD,
                        highlightthickness=0, bd=0, anchor="w",
                        command=lambda k=key, v=var: self._pick(k, v)
                    ).pack(anchor="w")
                row.config(height=ROW_H * len(paths))
                problems.append(
                    f"⚠ {label}: {len(paths)} file cocok. Pilih salah satu — "
                    f"builder akan memakai yang pertama secara alfabet kalau "
                    f"dibiarkan, dan itu belum tentu yang terbaru.")
                level = "warn" if level != "err" else "err"
            hline(self.srcbox)

        # ── Sheet mana di workbook pairing yang dipakai ────────────────
        # Builder memakai SEMUA sheet yang lolos klasifikasi. Di file nyata itu
        # tiga sheet yang saling tumpang tindih, membuat 10.915 dari 12.839 site
        # key jadi multi-record. Di sini daftarnya ditampilkan supaya bisa
        # dipangkas — defaultnya tetap sama dengan perilaku builder sekarang,
        # jadi tidak ada yang berubah diam-diam.
        self.sheet_vars = {}
        self._aktif_awal = set()
        pair = self.choice.get("pairing")
        if pair:
            builder = load_builder_module(self.p_builder.value)
            sheets = inspect_pairing_sheets(builder, pair)
            if not sheets:
                problems.append(
                    "⚠ Sheet workbook pairing belum bisa dibaca — isi "
                    "'Script builder' dulu supaya klasifikasinya bisa dipinjam.")
            else:
                hdr = tk.Frame(self.srcbox, bg=BG_CARD, height=ROW_H)
                hdr.pack(fill="x"); hdr.pack_propagate(False)
                tk.Label(hdr, text="Sheet pairing", bg=BG_CARD, fg=FG,
                         font=F_BODY, width=18, anchor="w").pack(side="left", padx=(0, 0))
                box = tk.Frame(hdr, bg=BG_CARD)
                box.pack(side="left", fill="both", expand=True)
                dipakai = 0
                for sh, role in sheets:
                    aktif = role in ("pairing", "sequence")
                    v = tk.IntVar(value=1 if aktif else 0)
                    self.sheet_vars[sh] = v
                    if aktif:
                        dipakai += 1
                    tag = f"  [{role}]" if role else "  [tidak dipakai builder]"
                    tk.Checkbutton(
                        box, text=f"{sh}{tag}", variable=v, bg=BG_CARD,
                        fg=FG if aktif else FG_DIM, font=F_SMALL,
                        selectcolor=BG_INPUT, activebackground=BG_CARD,
                        highlightthickness=0, bd=0, anchor="w",
                        state=("normal" if aktif else "disabled")
                    ).pack(anchor="w")
                hdr.config(height=max(ROW_H, 18 * len(sheets) + 8))
                self._aktif_awal = {sh for sh, r in sheets
                                    if r in ("pairing", "sequence")}
                hline(self.srcbox)
                n_pair = sum(1 for _, r in sheets if r == "pairing")
                if n_pair > 1:
                    problems.append(
                        f"⚠ {n_pair} sheet diklasifikasi 'pairing' dan semuanya "
                        f"akan dipakai. Sheet yang saling tumpang tindih membuat "
                        f"satu site tercatat berkali-kali, dan pemenangnya "
                        f"ditentukan urutan.\n"
                        f"    Hilangkan centang yang bukan sumber utama "
                        f"(biasanya sisakan 'TRUE' saja).")
                    level = "warn" if level != "err" else "err"

        # Builder mencari sheet Sequence di ep_jabo DAN pairing — periksa dua-duanya.
        self.need_seq = False
        punya = []
        for key in ("ep_jabo", "pairing"):
            f = self.choice.get(key)
            if not f:
                continue
            has, _ = workbook_has_sequence(f)
            if has:
                punya.append(SOURCE_PATTERNS[key][1])

        if punya:
            problems.append(f"✓ Sheet Sequence ada di {', '.join(punya)}.")
        elif self.choice.get("pairing"):
            self.need_seq = True
            if not self.p_rinjani.value:
                auto = find_rinjani(self.p_ref.value)
                if auto:
                    self.p_rinjani.set(auto)
                    self.app.save_pref("rinjani_master", auto)
            if self.p_rinjani.value and os.path.isfile(self.p_rinjani.value):
                problems.append(
                    "✓ Sheet Sequence tidak ada di workbook mana pun — akan "
                    "DIBUATKAN OTOMATIS dari "
                    f"{os.path.basename(self.p_rinjani.value)} saat kamu menekan "
                    "Bangun.\n"
                    "    File aslimu tidak disentuh; sheet disisipkan ke salinan "
                    "sementara.")
            else:
                problems.append(
                    "⚠ Sheet Sequence tidak ada, dan file Rinjani belum "
                    "ditemukan. Tanpa keduanya, keep_drop / site_id_xl / "
                    "mocn_datetime akan kosong dan 2G GCell kemungkinan hilang.\n"
                    "    Isi baris 'Master Rinjani' di atas.")
                level = "warn" if level != "err" else "err"

        self.msg.show(problems if problems else "✓ Semua sumber siap.", level)
        self.app.set_status("Siap")

    def _pick(self, key, var):
        self.choice[key] = var.get()

    def _log(self, text, kind="info"):
        # Panel per halaman dihapus — semuanya menuju dok log global supaya
        # riwayatnya bertahan saat pindah tab.
        self.app.log(text, kind)

    # ── jalankan ────────────────────────────────────────────────────────
    def _run(self):
        if self.running:
            return
        missing = [SOURCE_PATTERNS[k][1] for k, v in self.choice.items() if not v]
        if missing:
            self.msg.show(f"⚠ Belum dipilih / tidak ketemu: {', '.join(missing)}",
                          "warn")
            return
        if not self.p_out.value or not self.p_builder.value:
            self.msg.show("⚠ Folder output dan script builder harus diisi.", "warn")
            return

        # Log TIDAK dibersihkan tiap run — riwayat antar run justru yang
        # paling sering dibutuhkan saat membandingkan hasil.
        self.app.log("─" * 60, "dim")
        self.running = True
        self.btn.enable(False); self.btn.set_text("Membangun...")
        self.app.set_progress(5, "Menyiapkan input...")
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        import tempfile
        try:
            # Folder input bersih: hanya file yang DIPILIH, tanpa memindahkan
            # apa pun milikmu. Hardlink dulu (instan), salin kalau tidak bisa.
            stage = tempfile.mkdtemp(prefix="siteref_in_")
            self._say(f"Folder input sementara: {stage}", "dim")
            # Workbook pairing disalin (bukan di-link) kalau sheet Sequence
            # perlu disisipkan — supaya file aslimu tidak pernah berubah.
            inject = getattr(self, "need_seq", False) and bool(self.p_rinjani.value)
            svars = getattr(self, "sheet_vars", {})
            buang = [sh for sh, v in svars.items() if v.get() == 0
                     and sh in self._aktif_awal]
            rebuild = bool(buang)

            for key, src in self.choice.items():
                dst = os.path.join(stage, os.path.basename(src))
                if key == "pairing" and (inject or rebuild):
                    if rebuild:
                        keep = [sh for sh, v in svars.items() if v.get() == 1]
                        self._say(f"  menyusun ulang workbook pairing: "
                                  f"{len(keep)} sheet dipakai, {len(buang)} dibuang "
                                  f"({', '.join(buang)})", "warn")
                        # Dibaca mentah (header=None) lalu ditulis apa adanya,
                        # supaya baris judul / spanduk di atas header tidak
                        # bergeser dan deteksi header builder tetap benar.
                        with pd.ExcelWriter(dst, engine="openpyxl") as w:
                            for sh in keep:
                                pd.read_excel(src, sheet_name=sh, header=None
                                              ).to_excel(w, sheet_name=sh[:31],
                                                         header=False, index=False)
                        how = "disusun ulang"
                    else:
                        shutil.copy2(src, dst)
                        how = "salin (akan disisipi Sequence)"
                else:
                    try:
                        os.link(src, dst)
                        how = "link"
                    except Exception:
                        shutil.copy2(src, dst)
                        how = "salin"
                self._say(f"  {SOURCE_PATTERNS[key][1]:<14} {os.path.basename(src)}"
                          f"  ({how})", "info")

            if inject:
                self._say("\nMembuat sheet Sequence dari Rinjani ...", "dim")
                self.after(0, lambda: self.app.set_progress(12, "Menyiapkan Sequence..."))
                mk = load_seq_builder()
                if mk is None:
                    self._say("  [WARN] tools/make_sequence_sheet.py tidak ada — "
                              "Sequence dilewati.", "warn")
                else:
                    from pathlib import Path as _P
                    df_seq = mk.build(_P(self.p_rinjani.value), None,
                                      log=lambda t="": self._say("  " + str(t), "dim"))
                    target = os.path.join(stage,
                                          os.path.basename(self.choice["pairing"]))
                    with pd.ExcelWriter(target, engine="openpyxl", mode="a",
                                        if_sheet_exists="replace") as w:
                        df_seq.to_excel(w, sheet_name="JaboSeq", index=False)
                    self._say(f"  sheet 'JaboSeq' disisipkan: {len(df_seq):,} baris",
                              "ok")

            self._say("\nMenjalankan builder v11 ...", "dim")
            self.after(0, lambda: self.app.set_progress(20, "Membangun siteref..."))
            cmd = [sys.executable, self.p_builder.value,
                   "--input-dir", stage,
                   "--output-dir", self.p_out.value]
            if self.c_filter.value == "all":
                cmd.append("--all-clusters")
            self._say(f"  cluster filter: "
                      f"{'DIMATIKAN (semua cluster)' if self.c_filter.value == 'all' else 'core cluster saja'}",
                      "dim")
            proc = subprocess.Popen(cmd, stdout=subprocess.PIPE,
                                    stderr=subprocess.STDOUT, text=True,
                                    encoding="utf-8", errors="replace", bufsize=1)
            for line in proc.stdout:
                line = line.rstrip()
                kind = ("err" if "[ERROR]" in line or "Traceback" in line
                        else "warn" if "[WARN]" in line
                        else "ok" if "DONE" in line else "info")
                self._say(line, kind)
            rc = proc.wait()
            shutil.rmtree(stage, ignore_errors=True)

            if rc != 0:
                self.after(0, lambda: self._done(False, f"Builder keluar dengan kode {rc}."))
                return

            out_csv = os.path.join(self.p_out.value, "final",
                                   "safe_siteref_cell_level.csv")
            if not os.path.isfile(out_csv):
                self.after(0, lambda: self._done(False,
                           f"Builder selesai tapi {out_csv} tidak ada."))
                return

            self._say("\nMemvalidasi hasil ...", "dim")
            self.after(0, lambda: self.app.set_progress(80, "Memvalidasi..."))
            checker = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                   "siteref_check.py")
            if os.path.isfile(checker):
                cp = subprocess.run([sys.executable, checker, "--siteref", out_csv],
                                    capture_output=True, text=True,
                                    encoding="utf-8", errors="replace")
                for line in (cp.stdout or "").splitlines():
                    kind = ("err" if "GAGAL" in line else
                            "ok" if "LULUS" in line else "info")
                    self._say(line, kind)
                ok = cp.returncode == 0
                self.after(0, lambda: self._done(
                    ok, "Semua pemeriksaan lulus." if ok
                        else "Ada pemeriksaan yang gagal — lihat LOG."))
            else:
                self._say("siteref_check.py tidak ada di folder ini — "
                          "validasi dilewati.", "warn")
                self.after(0, lambda: self._done(True, "Build selesai (tanpa validasi)."))
        except Exception as exc:
            # Nama exception dihapus Python di akhir blok except. Lambda di
            # dalam after() jalan setelah itu, jadi pesannya dibekukan di sini.
            pesan = f"{type(exc).__name__}: {exc}"
            self.after(0, lambda m=pesan: self._done(False, m))

    def _say(self, text, kind="info"):
        self.after(0, lambda: self._log(text, kind))

    def _done(self, ok, text):
        self.running = False
        self.btn.enable(True); self.btn.set_text("Bangun SiteRef")
        self.app.set_progress(100 if ok else 0, "Selesai" if ok else "Gagal")
        self.msg.show(("✓ " if ok else "✗ ") + text, "ok" if ok else "err")
        self.app.set_status("Selesai" if ok else "Gagal")



class Prs5GPage(Page):
    """Generate Input PRS 5G.

    Semua bagiannya sudah berupa fungsi level-modul di app_gui — hanya
    ORKESTRASINYA yang selama ini terkurung di dalam App._prs_generate(),
    sebuah method kelas UI. Itu sebabnya alur ini juga tidak bisa dibekukan
    golden master. Di sini urutannya disusun ulang dengan memanggil fungsi
    yang sama persis; tidak ada logika yang disalin.
    """

    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("Generate Input PRS 5G")
        self.running = False
        self.q = queue.Queue()

        setup = Card(self, padx=CARD_PAD, pady=10)
        setup.pack(fill="x")
        self.p_master = PathRow(setup.inner, "Master NR Cell",
                                app.prefs.get("prs_master", ""),
                                lambda v: app.save_pref("prs_master", v), "file")
        self.p_master.pack(fill="x")
        self.p_gnb = PathRow(setup.inner, "gNodeB CSV (opsional)",
                             app.prefs.get("prs_gnb", ""),
                             lambda v: app.save_pref("prs_gnb", v), "file")
        self.p_gnb.pack(fill="x")
        self.p_siteref = PathRow(setup.inner, "Rinjani siteref (opsional)",
                                 app.prefs.get("prs_siteref", ""),
                                 lambda v: app.save_pref("prs_siteref", v), "file")
        self.p_siteref.pack(fill="x")
        self.p_out = PathRow(setup.inner, "Folder output",
                             app.prefs.get("prs_out", ""),
                             lambda v: app.save_pref("prs_out", v), last=True)
        self.p_out.pack(fill="x")

        mode = Card(self, padx=CARD_PAD, pady=10)
        mode.pack(fill="x", pady=(12, 0))
        self.c_mode = ChoiceRow(
            mode.inner, "Cara mencocokkan",
            [("manual", "daftar site / gNodeB"), ("cluster", "nama cluster")],
            app.prefs.get("prs_mode", "manual"), self._on_mode)
        self.c_mode.pack(fill="x")
        self.c_out = ChoiceRow(
            mode.inner, "Keluaran cluster",
            [("separate", "satu file per cluster"), ("combined", "gabung satu file")],
            app.prefs.get("prs_cluster_out", "separate"),
            lambda v: app.save_pref("prs_cluster_out", v), last=True)
        self.c_out.pack(fill="x")

        inp = Card(self, title="Daftar masukan")
        inp.pack(fill="both", expand=True, pady=(12, 0))
        self.lbl_inp = tk.Label(inp.inner, text="", bg=BG_CARD, fg=FG_DIM,
                                font=F_SMALL, anchor="w", justify="left")
        self.lbl_inp.pack(fill="x", pady=(0, 6))
        w = tk.Frame(inp.inner, bg=BORDER)
        w.pack(fill="both", expand=True)
        self.txt = tk.Text(w, bg=BG_INPUT, fg=FG, font=F_LOG, relief="flat",
                           bd=0, height=6, wrap="none", insertbackground=FG)
        self.txt.pack(fill="both", expand=True, padx=1, pady=1)
        self.msg = MessageBox(inp.inner)
        self.msg.pack(fill="x")

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", pady=12)
        self.btn = Btn(bar, "Generate", self._run, primary=True, bg=BG)
        self.btn.pack(side="left")
        self.hint = tk.Label(bar, text="", bg=BG, fg=FG_DIM, font=F_SMALL)
        self.hint.pack(side="left", padx=12)


        self._on_mode(self.c_mode.value)

    def _on_mode(self, v):
        self.app.save_pref("prs_mode", v)
        if v == "cluster":
            self.lbl_inp.config(text="satu nama cluster per baris  ·  "
                                     "dicari di gNodeB CSV dulu, lalu siteref")
        else:
            self.lbl_inp.config(text="satu site code atau nama gNodeB per baris  ·  "
                                     "boleh dicampur")

    def _log(self, text, kind="info"):
        # Panel per halaman dihapus — semuanya menuju dok log global supaya
        # riwayatnya bertahan saat pindah tab.
        self.app.log(text, kind)

    def _run(self):
        if self.running:
            return
        master = self.p_master.value
        out = self.p_out.value
        if not master or not os.path.isfile(master):
            self.msg.show("⚠ Master NR Cell belum dipilih atau tidak ditemukan.",
                          "warn"); return
        if not out:
            self.msg.show("⚠ Folder output belum dipilih.", "warn"); return
        baris = app_gui.prs_parse_input_list(self.txt.get("1.0", "end"))
        if not baris:
            self.msg.show("⚠ Daftar masukan masih kosong.", "warn"); return
        if self.c_mode.value == "cluster" and not (self.p_gnb.value or
                                                   self.p_siteref.value):
            self.msg.show("⚠ Mode cluster butuh gNodeB CSV dan/atau Rinjani "
                          "siteref untuk menerjemahkan nama cluster jadi "
                          "daftar gNodeB.", "warn"); return

        # Log TIDAK dibersihkan tiap run — riwayat antar run justru yang
        # paling sering dibutuhkan saat membandingkan hasil.
        self.app.log("─" * 60, "dim")
        self.running = True
        self.btn.enable(False); self.btn.set_text("Memproses...")
        self.app.set_progress(5, "Memuat master...")
        threading.Thread(target=self._worker, args=(baris,), daemon=True).start()
        self.after(0, self._poll)

    def _worker(self, baris):
        def q(msg, kind="info"):
            self.q.put({"type": "log", "text": str(msg), "kind": kind})
        try:
            master = self.p_master.value
            out_dir = self.p_out.value
            os.makedirs(out_dir, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")

            q(f"[1] Memuat master NR Cell: {os.path.basename(master)}")
            records = app_gui.prs_load_master(master, log_fn=q)
            q(f"    -> {len(records):,} baris cell", "ok")

            gnb_maps = sr_maps = None
            if self.p_gnb.value and os.path.isfile(self.p_gnb.value):
                q("[2] Memuat gNodeB CSV ...")
                gnb_maps = app_gui.prs_load_gnb_csv(self.p_gnb.value, log_fn=q)
                q(f"    -> {len(gnb_maps[0]):,} object group", "ok")
            if self.p_siteref.value and os.path.isfile(self.p_siteref.value):
                q("[3] Memuat Rinjani siteref ...")
                sr_maps = app_gui.prs_load_siteref(self.p_siteref.value, log_fn=q)
                q(f"    -> {len(sr_maps[0]):,} cluster", "ok")

            files = []
            if self.c_mode.value == "manual":
                sites = [x for x in baris if app_gui._SITE_CODE_RE.match(x)]
                gnbs = [x for x in baris if not app_gui._SITE_CODE_RE.match(x)]
                q(f"[4] Mencocokkan {len(sites)} site + {len(gnbs)} gNodeB ...")
                matched, rpt = app_gui.prs_match_records(records, sites, gnbs)
                for s in rpt.get("not_found_site_codes", []):
                    q(f"    site tidak ketemu: {s}", "warn")
                for g in rpt.get("not_found_gnb_names", []):
                    q(f"    gNodeB tidak ketemu: {g}", "warn")
                if not matched:
                    self.q.put({"type": "done", "files": [], "pairs": 0}); return
                ox = os.path.join(out_dir, f"Input_PRS_5G_{ts}.xlsx")
                ot = os.path.join(out_dir, f"Input_PRS_5G_{ts}_rootcause.txt")
                app_gui.prs_write_input_prs_xlsx(matched, ox)
                app_gui.prs_write_rootcause_txt(rpt, sites, gnbs, master, ox, ot,
                                                gnb_csv_path=self.p_gnb.value or None,
                                                siteref_path=self.p_siteref.value or None)
                files = [ox, ot]
                q(f"    ✓ {rpt.get('total_matched_rows', 0):,} pasangan -> "
                  f"{os.path.basename(ox)}", "ok")
                self.q.put({"type": "done", "files": files,
                            "pairs": rpt.get("total_matched_rows", 0)})
                return

            # ── mode cluster ────────────────────────────────────────────
            gabung = self.c_out.value == "combined"
            rc_dir = os.path.join(out_dir, "rootcause")
            os.makedirs(rc_dir, exist_ok=True)
            hasil, total = [], 0
            for cn in baris:
                sumber, cl_gnbs, cl_sites = None, [], []
                if gnb_maps is not None:
                    disp, g = app_gui.prs_resolve_cluster_via_gnb_csv(cn, *gnb_maps)
                    if g:
                        sumber, cl_gnbs = f"gNodeB CSV ({disp})", g
                if not cl_gnbs and sr_maps is not None:
                    disp, st = app_gui.prs_resolve_cluster_via_siteref(cn, *sr_maps)
                    if st:
                        sumber, cl_sites = f"Siteref ({disp})", st
                if not cl_gnbs and not cl_sites:
                    q(f'    "{cn}" tidak ketemu di sumber mana pun', "warn")
                    continue
                matched, rpt = app_gui.prs_match_records(records, cl_sites, cl_gnbs)
                n_miss = (len(rpt.get("not_found_site_codes", []))
                          + len(rpt.get("not_found_gnb_names", [])))
                total += rpt.get("total_matched_rows", 0)
                q(f"    {cn}: {rpt.get('total_matched_rows', 0):,} pasangan, "
                  f"{rpt.get('total_unique_gnb', 0)} gNodeB"
                  + (f" | {n_miss} tidak ketemu" if n_miss else ""),
                  "warn" if n_miss else "ok")
                aman = re.sub(r'[/\\:*?"<>|]', "_", cn)
                otxt = os.path.join(rc_dir, f"{aman}_rootcause.txt")
                app_gui.prs_write_rootcause_txt(
                    rpt, cl_sites, cl_gnbs, master, out_dir, otxt,
                    cluster_name=cn, cluster_source=sumber,
                    cluster_gnbs=cl_gnbs, cluster_sites=cl_sites,
                    gnb_csv_path=self.p_gnb.value or None,
                    siteref_path=self.p_siteref.value or None)
                if gabung:
                    hasil.append({"cluster_name": cn, "matched_rows": matched,
                                  "report": rpt, "source": sumber or ""})
                else:
                    ox = os.path.join(out_dir, f"{aman}.xlsx")
                    app_gui.prs_write_input_prs_xlsx(matched, ox)
                    files.append(ox)
            if gabung and hasil:
                oc = os.path.join(out_dir, f"Input_PRS_5G_Combined_{ts}.xlsx")
                app_gui.prs_write_combined_xlsx(hasil, oc)
                files.append(oc)
            self.q.put({"type": "done", "files": files, "pairs": total})
        except Exception as exc:
            pesan = f"{type(exc).__name__}: {exc}"
            self.q.put({"type": "error", "text": pesan})

    def _poll(self):
        habis = False
        try:
            while True:
                m = self.q.get_nowait()
                t = m.get("type")
                if t == "log":
                    self._log(m.get("text", ""), m.get("kind", "info"))
                elif t == "error":
                    self._log(m.get("text", ""), "err")
                    self.msg.show("✗ " + m.get("text", ""), "err")
                    habis = True
                elif t == "done":
                    n = len(m.get("files", []))
                    if n:
                        self.msg.show(f"✓ Selesai — {m.get('pairs', 0):,} pasangan, "
                                      f"{n} file ditulis.", "ok")
                    else:
                        self.msg.show("⚠ Tidak ada yang cocok — tidak ada file "
                                      "ditulis.", "warn")
                    habis = True
        except queue.Empty:
            pass
        if habis:
            self.running = False
            self.btn.enable(True); self.btn.set_text("Generate")
            self.app.set_progress(100, "Selesai")
        else:
            self.after(120, self._poll)



def load_tracker_mod():
    """Muat tools/tracker_sync.py — jangan salin logika parsingnya.

    Baris header tab SSH SUMMARY dicari berdasarkan ISI, penanggalannya
    mengenali bulan Indonesia, dan baris agregat seperti 'Indoor' dibedakan
    dari cluster kanonikal. Semua itu sudah dipecahkan di sana; menyalinnya
    ke UI berarti dua tempat yang harus dijaga sinkron.
    """
    import importlib.util
    here = os.path.dirname(os.path.abspath(__file__))
    for cand in (os.path.join(here, "tools", "tracker_sync.py"),
                 os.path.join(here, "tracker_sync.py")):
        if os.path.isfile(cand):
            spec = importlib.util.spec_from_file_location("tracker_sync", cand)
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return mod
    return None


class TrackerPage(Page):
    """Monitoring ZMG XLSMART Tracker — BACA SAJA.

    Tracker adalah satu-satunya sumber kebenaran untuk LINGKUP: cluster mana
    milik partner mana, kapan MOCN-nya, dan status SSH-nya. Platform
    performance management perusahaan tidak punya sumbu itu sama sekali.

    Halaman ini tidak pernah menulis balik. Yang dilakukan hanya tiga:
      1. tarik tab SSH SUMMARY
      2. bandingkan dengan snapshot terakhir -> apa yang BERUBAH
      3. silangkan dengan siteref -> cluster yang sudah MOCN tapi belum ada
    """

    KOLOM = [("cluster", "Cluster", 34), ("area", "Area", 10),
             ("sow", "SOW", 9), ("partner", "Partner", 12),
             ("mocn_date_raw", "MOCN Date", 12), ("total_sites", "Sites", 7),
             ("_delta", "Perubahan", 26), ("_siteref", "Di siteref", 12)]

    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("ZMG Tracker")
        self.running = False
        self.baris = []
        self.q = queue.Queue()

        setup = Card(self, padx=CARD_PAD, pady=10)
        setup.pack(fill="x")
        self.p_snap = PathRow(setup.inner, "Folder snapshot",
                              app.prefs.get("tracker_snap", ""),
                              lambda v: app.save_pref("tracker_snap", v))
        self.p_snap.pack(fill="x")
        self.p_siteref = PathRow(setup.inner, "SiteRef cell-level (opsional)",
                                 app.prefs.get("tracker_siteref", ""),
                                 lambda v: app.save_pref("tracker_siteref", v),
                                 "file", last=True)
        self.p_siteref.pack(fill="x")

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", pady=10)
        self.btn = Btn(bar, "Tarik tracker", self._run, primary=True, bg=BG)
        self.btn.pack(side="left")
        Btn(bar, "Simpan snapshot", self._simpan, bg=BG).pack(side="left", padx=8)
        self.f_saring = tk.Entry(bar, bg=BG_INPUT, fg=FG, font=F_BODY,
                                 relief="flat", bd=0, width=26,
                                 insertbackground=FG, highlightthickness=1,
                                 highlightbackground=BORDER)
        self.f_saring.pack(side="left", padx=(16, 6))
        self.f_saring.bind("<KeyRelease>", lambda e: self._gambar())
        tk.Label(bar, text="saring", bg=BG, fg=FG_DIM,
                 font=F_SMALL).pack(side="left")
        self.hint = tk.Label(bar, text="", bg=BG, fg=FG_DIM, font=F_SMALL)
        self.hint.pack(side="right")

        self.msg = MessageBox(self)
        self.msg.pack(fill="x")

        tab = Card(self)
        tab.pack(fill="both", expand=True, pady=(10, 0))
        head = tk.Frame(tab.inner, bg=BG_CARD)
        head.pack(fill="x")
        for _k, judul, lebar in self.KOLOM:
            tk.Label(head, text=judul, bg=BG_CARD, fg=FG_DIM, font=F_SMALL_B,
                     anchor="w", width=lebar).pack(side="left")
        hline(tab.inner)
        self.area = ScrollArea(tab.inner, bg=BG_CARD)
        self.area.pack(fill="both", expand=True)

    # ── tarik ───────────────────────────────────────────────────────────
    def _run(self):
        if self.running:
            return
        mod = load_tracker_mod()
        if mod is None:
            self.msg.show("⚠ tools/tracker_sync.py tidak ada di sebelah "
                          "ui_app.py — tidak bisa menarik tracker.", "warn")
            return
        self.running = True
        self.btn.enable(False); self.btn.set_text("Menarik...")
        self.app.set_progress(10, "Menarik tracker...")
        threading.Thread(target=self._worker, args=(mod,), daemon=True).start()
        self.after(0, self._poll)

    def _worker(self, mod):
        def q(t, k="info"):
            self.q.put({"type": "log", "text": t, "kind": k})
        try:
            q(f"Menarik tab SSH SUMMARY (gid={mod.GID_SSH_SUMMARY}) ...")
            raw = mod.fetch_sheet_csv(mod.SHEET_ID, mod.GID_SSH_SUMMARY)
            baris = mod.parse_ssh_summary(raw)
            q(f"  {len(baris):,} baris cluster terbaca", "ok")

            lama = self._snapshot_terakhir()
            if lama:
                q(f"  membandingkan dengan snapshot {lama['nama']}")
                self._bandingkan(baris, lama["data"], q)
            else:
                q("  belum ada snapshot — perubahan tidak bisa dihitung", "warn")

            sr = self.p_siteref.value
            if sr and os.path.isfile(sr):
                q("  menyilangkan dengan siteref ...")
                self._silang_siteref(baris, sr, q)
            self.q.put({"type": "done", "baris": baris})
        except Exception as exc:
            self.q.put({"type": "error", "text": f"{type(exc).__name__}: {exc}"})

    # ── snapshot & pembanding ───────────────────────────────────────────
    def _snapshot_terakhir(self):
        d = self.p_snap.value
        if not d or not os.path.isdir(d):
            return None
        f = sorted(x for x in os.listdir(d)
                   if x.startswith("tracker_") and x.endswith(".json"))
        if not f:
            return None
        try:
            with open(os.path.join(d, f[-1]), encoding="utf-8") as fh:
                return {"nama": f[-1], "data": json.load(fh)}
        except Exception:
            return None

    def _bandingkan(self, baru, lama, q):
        peta = {r.get("cluster"): r for r in lama}
        n_baru = n_ubah = 0
        for r in baru:
            k = r.get("cluster")
            if k not in peta:
                r["_delta"] = "BARU di tracker"
                n_baru += 1
                q(f"    + cluster baru: {k}", "warn")
                continue
            beda = [f for f in ("mocn_date_raw", "total_sites", "partner", "sow")
                    if str(peta[k].get(f, "")) != str(r.get(f, ""))]
            if beda:
                r["_delta"] = "berubah: " + ", ".join(beda)
                n_ubah += 1
                for f in beda:
                    q(f"    ~ {k} · {f}: {peta[k].get(f, '')!r} -> "
                      f"{r.get(f, '')!r}", "warn")
        hilang = [k for k in peta if k not in {r.get("cluster") for r in baru}]
        for k in hilang:
            q(f"    - hilang dari tracker: {k}", "warn")
        q(f"  {n_baru} baru · {n_ubah} berubah · {len(hilang)} hilang",
          "warn" if (n_baru or n_ubah or hilang) else "ok")

    def _silang_siteref(self, baris, path, q):
        try:
            import pandas as _pd
            df = _pd.read_csv(path, usecols=["cluster"], dtype=str,
                              low_memory=False)
            ada = {str(x).strip() for x in df["cluster"].dropna()}
        except Exception as e:
            q(f"    siteref tidak terbaca: {e}", "warn")
            return
        kosong = 0
        for r in baris:
            if not r.get("canonical"):
                r["_siteref"] = "-"
                continue
            if r.get("cluster") in ada:
                r["_siteref"] = "ada"
            else:
                r["_siteref"] = "TIDAK ADA"
                kosong += 1
                if r.get("mocn_date_raw"):
                    q(f"    ! {r['cluster']} sudah punya MOCN Date "
                      f"({r['mocn_date_raw']}) tapi belum ada di siteref", "err")
        q(f"  {kosong} cluster kanonikal belum ada di siteref",
          "warn" if kosong else "ok")

    def _simpan(self):
        d = self.p_snap.value
        if not d:
            self.msg.show("⚠ Folder snapshot belum dipilih.", "warn"); return
        if not self.baris:
            self.msg.show("⚠ Belum ada data — tarik tracker dulu.", "warn"); return
        os.makedirs(d, exist_ok=True)
        f = os.path.join(d, f"tracker_{datetime.now():%Y%m%d_%H%M%S}.json")
        bersih = [{k: v for k, v in r.items() if not k.startswith("_")}
                  for r in self.baris]
        with open(f, "w", encoding="utf-8") as fh:
            json.dump(bersih, fh, ensure_ascii=False, indent=1)
        self.app.log(f"snapshot disimpan: {os.path.basename(f)}", "ok", "Tracker")
        self.msg.show(f"✓ Snapshot disimpan: {os.path.basename(f)}", "ok")

    # ── tampilan ────────────────────────────────────────────────────────
    def _gambar(self):
        self.area.clear()
        cari = (self.f_saring.get() or "").strip().lower()
        n = 0
        for r in self.baris:
            if cari and cari not in " ".join(
                    str(r.get(k, "")) for k, _, _ in self.KOLOM).lower():
                continue
            n += 1
            row = tk.Frame(self.area.inner, bg=BG_CARD)
            row.pack(fill="x")
            for k, _judul, lebar in self.KOLOM:
                v = str(r.get(k, "") or "")
                warna = FG_DIM
                if k == "_delta" and v:
                    warna = WARN
                elif k == "_siteref":
                    warna = ERR if v == "TIDAK ADA" else FG_DIM
                elif k == "cluster":
                    warna = FG if r.get("canonical") else FG_DIM
                tk.Label(row, text=v[:lebar + 6], bg=BG_CARD, fg=warna,
                         font=F_LOG, anchor="w", width=lebar).pack(side="left")
            hline(self.area.inner)
        self.hint.config(text=f"{n:,} dari {len(self.baris):,} baris")

    def _poll(self):
        habis = False
        try:
            while True:
                m = self.q.get_nowait()
                t = m.get("type")
                if t == "log":
                    self.app.log(m.get("text", ""), m.get("kind", "info"),
                                 "Tracker")
                elif t == "error":
                    self.app.log(m.get("text", ""), "err", "Tracker")
                    self.msg.show("✗ " + m.get("text", ""), "err")
                    habis = True
                elif t == "done":
                    self.baris = m.get("baris", [])
                    self._gambar()
                    kanon = sum(1 for r in self.baris if r.get("canonical"))
                    self.msg.show(f"✓ {len(self.baris):,} baris · {kanon} cluster "
                                  f"kanonikal. Tracker dibaca saja, tidak ditulis.",
                                  "ok")
                    habis = True
        except queue.Empty:
            pass
        if habis:
            self.running = False
            self.btn.enable(True); self.btn.set_text("Tarik tracker")
            self.app.set_progress(100, "Selesai")
        else:
            self.after(150, self._poll)


class ListPage(Page):
    def _open_legacy(self):
        """Jalankan app_gui.py sebagai proses terpisah."""
        if not APP_GUI_DIR:
            self.app.set_status("app_gui.py tidak ketemu")
            return
        try:
            subprocess.Popen([sys.executable,
                              os.path.join(APP_GUI_DIR, "app_gui.py")],
                             cwd=APP_GUI_DIR)
            self.app.set_status("app lama dibuka di jendela terpisah")
        except Exception as e:
            self.app.set_status(f"gagal membuka app lama: {e}")

    def __init__(self, master, app, title, subtitle, items, dim=False):
        super().__init__(master, app)
        self.head(title, subtitle)
        area = ScrollArea(self, bg=BG)
        area.pack(fill="both", expand=True)
        for name, desc in items:
            c = Card(area.inner, padx=CARD_PAD, pady=12)
            c.pack(fill="x", pady=(0, 8))
            row = tk.Frame(c.inner, bg=BG_CARD); row.pack(fill="x")
            # Alat-alat ini belum dipindahkan ke UI baru. Daripada tombol yang
            # tidak melakukan apa-apa, ia membuka app lama — di sana semuanya
            # sudah berfungsi. Jujur dan langsung berguna.
            Btn(row, "Buka di app lama", self._open_legacy).pack(side="right")
            left = tk.Frame(row, bg=BG_CARD)
            left.pack(side="left", fill="x", expand=True)
            tk.Label(left, text=name, bg=BG_CARD, fg=FG_DIM if dim else FG,
                     font=F_CARD, anchor="w").pack(fill="x")
            tk.Label(left, text=desc, bg=BG_CARD, fg=FG_DIM, font=F_BODY,
                     anchor="w").pack(fill="x", pady=(2, 0))


# Hanya yang BELUM ada di tab lain. TQL Generator sudah di tab Request,
# Processor 5G ikut jalan di tab Harian, Build SiteRef punya tabnya sendiri,
# dan PRS 5G kini juga. Menampilkannya di sini hanya menyesatkan.
TOOLS = [("KPI Dictionary", "Alias nama KPI — belum dipindah, buka di app lama")]

ARCHIVE = [("Data Library", "Import Excel ke store Parquet"),
           ("RNO Request", "Query dari store Parquet — butuh Data Library terisi"),
           ("MOCN Lookup", "Resolusi Before/After/Transition per baris"),
           ("Export History", "Riwayat & backup bundle")]


# ════════════════════════════════════════════════════════════════════════════
#  Shell
# ════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    NAV = ["Harian", "SiteRef", "Tracker", "Request", "Site by Request", "PRS 5G", "Alat", "Arsip"]

    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1080x720")
        self.minsize(940, 620)
        self.configure(bg=BG)
        self.prefs = self._load_prefs()
        self._style()

        rail = tk.Frame(self, bg=BG_RAIL, width=RAIL_W)
        rail.pack(side="left", fill="y"); rail.pack_propagate(False)
        head = tk.Frame(rail, bg=BG_RAIL, height=RAIL_HEAD_H)
        head.pack(fill="x"); head.pack_propagate(False)
        tk.Label(head, text=RAIL_TITLE, bg=BG_RAIL, fg=FG, font=F_SMALL_B,
                 anchor="w").pack(fill="both", expand=True, padx=(20, 0))
        tk.Frame(rail, bg=BORDER, height=1).pack(fill="x")

        body = tk.Frame(self, bg=BG)
        body.pack(side="left", fill="both", expand=True)

        status = tk.Frame(body, bg=BG_RAIL, height=STATUS_H)
        status.pack(fill="x", side="bottom"); status.pack_propagate(False)
        self.status = tk.Label(status, text="Siap", bg=BG_RAIL, fg=FG_DIM,
                               font=F_SMALL, anchor="w")
        self.status.pack(side="left", padx=PAD_X)
        self.pbar = ttk.Progressbar(status, mode="determinate", length=200,
                                    maximum=100, style="RNO.Horizontal.TProgressbar")

        # Konten dan log dipisah PanedWindow supaya tinggi log bisa ditarik
        # sesuka hati — kadang perlu dua baris, kadang perlu setengah layar.
        split = tk.PanedWindow(body, orient="vertical", bg=BORDER,
                               sashwidth=4, sashrelief="flat", bd=0)
        split.pack(fill="both", expand=True)
        self.container = tk.Frame(split, bg=BG)
        self.logdock = LogDock(split, self)
        split.add(self.container, stretch="always", minsize=220)
        split.add(self.logdock, minsize=90, height=190)

        self.navbtns = {}
        for name in self.NAV:
            b = tk.Label(rail, text=name, bg=BG_RAIL, fg=FG_DIM, font=F_BODY,
                         anchor="w", padx=20, pady=9, cursor="hand2")
            b.pack(fill="x")
            b.bind("<Button-1>", lambda e, n=name: self.show(n))
            self.navbtns[name] = b

        self.pages = {
            "Harian": DailyPage(self.container, self),
            "SiteRef": BuildPage(self.container, self),
            "Tracker": TrackerPage(self.container, self),
            "Request": RequestPage(self.container, self),
            "Site by Request": SiteRequestPage(self.container, self),
            "PRS 5G": Prs5GPage(self.container, self),
            "Alat": ListPage(self.container, self, "Alat",
                             "Kumpulan alat yang dipakai di luar alur harian.",
                             TOOLS),
            "Arsip": ListPage(self.container, self, "Arsip",
                              "Fitur ini tidak dipakai dalam alur harian. Tetap "
                              "berfungsi seperti biasa, hanya dipindah ke sini "
                              "agar layar utama tidak penuh.", ARCHIVE, dim=True),
        }
        self.show("Harian")
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def log(self, text, kind="info", halaman=""):
        """Semua halaman menulis ke sini, bukan ke panel masing-masing."""
        try:
            self.logdock.tulis(text, kind, halaman or getattr(self, "aktif", ""))
        except Exception:
            pass

    def _style(self):
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure("RNO.Horizontal.TProgressbar", troughcolor=BG_INPUT,
                     background=ACCENT, borderwidth=0, thickness=6)

    def _load_prefs(self):
        try:
            with open(PREFS_PATH, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def save_pref(self, k, v):
        self.prefs[k] = v
        try:
            os.makedirs(os.path.dirname(PREFS_PATH), exist_ok=True)
            with open(PREFS_PATH, "w", encoding="utf-8") as f:
                json.dump(self.prefs, f, indent=2)
        except Exception:
            pass                       # preferensi best-effort

    def show(self, name):
        self.aktif = name
        for p in self.pages.values():
            p.pack_forget()
        for n, b in self.navbtns.items():
            b.config(bg=BG_CARD if n == name else BG_RAIL,
                     fg=FG if n == name else FG_DIM)
        self.pages[name].pack(fill="both", expand=True)

    def set_status(self, text):
        self.status.config(text=text)

    def set_progress(self, pct, label=""):
        if pct <= 0:
            self.pbar.pack_forget()
        else:
            if not self.pbar.winfo_ismapped():
                self.pbar.pack(side="right", padx=PAD_X)
            self.pbar["value"] = max(0, min(100, pct))
        if label:
            self.status.config(text=label)

    def _on_close(self):
        daily = self.pages.get("Harian")
        if daily is not None and getattr(daily, "running", False):
            import tkinter.messagebox as mb
            if not mb.askokcancel(
                    "Proses sedang berjalan",
                    "Proses masih berjalan. Menutup sekarang akan "
                    "menghentikannya di tengah jalan dan file hasilnya bisa "
                    "tidak lengkap.\n\nTetap tutup?"):
                return
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
