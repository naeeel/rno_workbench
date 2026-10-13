# [F1] dipindah dari cluster_siteref_toolkit/tools/ui_prototype_v2.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ui_prototype_v2.py — hasil terjemahan mockup Claude Design ke Tkinter

Semua ukuran di file ini diambil langsung dari "RNO Tools Mockup.dc.html".
Tidak ada angka yang saya karang; kalau ada yang terasa meleset, sumbernya
ada di tabel SPEC di bawah dan bisa dicocokkan ulang.

────────────────────────────────────────────────────────────────────────────
DUA HAL TEKNIS YANG MENENTUKAN KEMIRIPAN
────────────────────────────────────────────────────────────────────────────

1. UKURAN FONT NEGATIF.
   Mockup memberi ukuran dalam piksel (font-size:13px). Tkinter menafsirkan
   angka POSITIF sebagai poin dan angka NEGATIF sebagai piksel. Jadi 13px
   harus ditulis ("Segoe UI", -13), bukan ("Segoe UI", 13) — yang terakhir
   menghasilkan teks ~33% lebih besar dan seluruh tata letak melar.

2. WARNA rgba DIRATAKAN JADI SOLID.
   Mockup memakai latar bertint seperti rgba(232,179,57,0.12) di atas kartu
   #272727. Tkinter tidak punya alpha, jadi nilainya sudah saya hitung jadi
   warna solid yang setara — lihat konstanta WARN_BG / WARN_BD dan kawan.

YANG TIDAK BISA DITIRU TKINTER
   letter-spacing:0.5px pada label "RNO TOOLS" — Tkinter tidak punya kontrol
   jarak antarhuruf. Dibiarkan apa adanya; selisihnya beberapa piksel dan
   tidak mengubah tata letak.

────────────────────────────────────────────────────────────────────────────
SPEC — sumber setiap angka
────────────────────────────────────────────────────────────────────────────
  rail lebar                190      header rail tinggi        48
  rail header padding-left   20      rail header font          12
  konten padding            20 / 24  judul halaman font        20 semibold
  subjudul font             13       subjudul margin-top        4
  subjudul margin-bottom    16       kartu padding             16
  kartu pengaturan padding  10 / 16  judul kartu font          14 semibold
  judul kartu margin-bottom 10       baris path tinggi         30
  label path lebar         130       tautan "ganti" lebar      50
  header tabel tinggi       30       header tabel font         12 semibold
  baris tabel tinggi        30       baris tabel font          13
  kolom TEKNOLOGI lebar     90       kolom PERIODE lebar       90
  kolom BARIS lebar         80       padding sel kiri/kanan     8
  kotak pesan padding      10 / 12   kotak pesan margin-top    10
  label LOG font            12 semibold  label LOG margin-bot    6
  tombol padding            6 / 16   tombol font               12
  tag langkah font          11 semibold  tag padding            3 / 8
  jendela                 1080 x 720
────────────────────────────────────────────────────────────────────────────

STATUS: masih prototipe. Titik integrasi ditandai `# >>> INTEGRASI:`.
"""

from __future__ import annotations

import json
import os
import tkinter as tk
from tkinter import filedialog, ttk

APP_TITLE = "Cluster Siteref Processor"
RAIL_TITLE = "RNO TOOLS"
PREFS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "config", "ui_prefs.json")

# ── Warna (langsung dari mockup) ─────────────────────────────────────────────
BG        = "#1F1F1F"   # latar konten
BG_RAIL   = "#181818"   # rail kiri
BG_CARD   = "#272727"   # kartu
BG_INPUT  = "#333333"   # header tabel, kotak input
BG_LOG    = "#141414"   # latar log (= body background mockup)
FG        = "#E8E8E8"
FG_DIM    = "#9A9A9A"
ACCENT    = "#4CC2FF"
OK        = "#6CCB5F"
WARN      = "#E8B339"
BORDER    = "#3A3A3A"

# ── rgba mockup, sudah diratakan di atas BG_CARD (#272727) ──────────────────
WARN_BG   = "#3E3829"   # rgba(232,179,57,0.12)
WARN_BD   = "#6B582D"   # rgba(232,179,57,0.35)
OK_BG     = "#2F3B2E"   # rgba(108,203,95,0.12)
OK_BD     = "#3F603B"   # rgba(108,203,95,0.35)
TAG_APP   = "#36657D"   # rgba(76,194,255,0.40)
TAG_MAN   = "#745F2E"   # rgba(232,179,57,0.40)

# ── Font — NEGATIF = piksel, sesuai satuan mockup ────────────────────────────
UI        = "Segoe UI"
UI_SEMI   = "Segoe UI Semibold"
MONO      = "Cascadia Mono"
F_TITLE   = (UI_SEMI, -20)
F_CARD    = (UI_SEMI, -14)
F_BODY    = (UI,      -13)
F_SMALL   = (UI,      -12)
F_SMALL_B = (UI_SEMI, -12)
F_TAG     = (UI_SEMI, -11)
F_LOG     = (MONO,    -12)

# ── Ukuran ──────────────────────────────────────────────────────────────────
RAIL_W, RAIL_HEAD_H = 190, 48
PAD_X, PAD_Y = 24, 20
CARD_PAD = 16
ROW_H = 30
LBL_W, CHG_W = 130, 50
COL_TECH, COL_PERIOD, COL_ROWS = 90, 90, 80
CELL_PAD = 8
STATUS_H = 32


# ════════════════════════════════════════════════════════════════════════════
#  Primitif
# ════════════════════════════════════════════════════════════════════════════

def hline(master, bg=BG_CARD):
    """Garis 1px — Tkinter tidak punya border-bottom, jadi pakai Frame tipis."""
    f = tk.Frame(master, bg=BORDER, height=1)
    f.pack(fill="x")
    return f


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
    """Tombol dengan padding 6/16 dan garis 1px, sesuai mockup.

    Dibungkus Frame karena tk.Button tidak bisa punya border 1px berwarna
    tanpa efek relief bawaan yang tidak diinginkan.
    """

    def __init__(self, master, text, command=None, primary=False, bg=BG_CARD):
        border = ACCENT if primary else BORDER
        super().__init__(master, bg=border, highlightthickness=0, bd=0)
        fill = ACCENT if primary else bg
        fg = "#0A0A0A" if primary else FG
        self.lbl = tk.Label(self, text=text, bg=fill, fg=fg, font=F_SMALL,
                            cursor="hand2", padx=16, pady=6)
        self.lbl.pack(padx=1, pady=1)
        if command:
            self.lbl.bind("<Button-1>", lambda e: command())


class Link(tk.Label):
    def __init__(self, master, text, command=None, bg=BG_CARD, **kw):
        super().__init__(master, text=text, bg=bg, fg=ACCENT, font=F_BODY,
                         cursor="hand2", **kw)
        if command:
            self.bind("<Button-1>", lambda e: command())


class PathRow(tk.Frame):
    """Baris path: label 130px | path | 'ganti' 50px, tinggi 30, garis bawah."""

    def __init__(self, master, label, value="", on_change=None, pick="dir",
                 last=False):
        super().__init__(master, bg=BG_CARD)
        self.value, self.on_change, self.pick = value, on_change, pick

        row = tk.Frame(self, bg=BG_CARD, height=ROW_H)
        row.pack(fill="x")
        row.pack_propagate(False)

        lw = tk.Frame(row, bg=BG_CARD, width=LBL_W)
        lw.pack(side="left", fill="y"); lw.pack_propagate(False)
        tk.Label(lw, text=label, bg=BG_CARD, fg=FG, font=F_BODY,
                 anchor="w").pack(fill="both", expand=True)

        cw = tk.Frame(row, bg=BG_CARD, width=CHG_W)
        cw.pack(side="right", fill="y"); cw.pack_propagate(False)
        Link(cw, "ganti", self._pick, anchor="e").pack(fill="both", expand=True)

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
        v = (filedialog.askdirectory() if self.pick == "dir"
             else filedialog.askopenfilename())
        if v:
            self.set(v)
            if self.on_change:
                self.on_change(v)

    def set(self, v):
        self.value = v
        self.lbl.config(text=self._short())


class MessageBox(tk.Frame):
    """Kotak pesan hijau/kuning. Warna sudah diratakan dari rgba mockup."""

    def __init__(self, master):
        super().__init__(master, bg=BG_CARD)
        self.box = tk.Frame(self, bg=OK_BG, highlightbackground=OK_BD,
                            highlightcolor=OK_BD, highlightthickness=1, bd=0)
        self.box.pack(fill="x", pady=(10, 0))
        self.lbl = tk.Label(self.box, text="", bg=OK_BG, fg=OK, font=F_BODY,
                            anchor="w", justify="left", wraplength=760)
        self.lbl.pack(fill="x", padx=12, pady=10)

    def show(self, lines, warn=False):
        bg, bd, fg = (WARN_BG, WARN_BD, WARN) if warn else (OK_BG, OK_BD, OK)
        self.box.config(bg=bg, highlightbackground=bd, highlightcolor=bd)
        self.lbl.config(bg=bg, fg=fg,
                        text="\n".join(lines) if isinstance(lines, list) else lines)


# ════════════════════════════════════════════════════════════════════════════
#  Pemindai pra-terbang
# ════════════════════════════════════════════════════════════════════════════

def preflight_scan(input_dir):
    """Periksa isi folder input SEBELUM diproses.

    >>> INTEGRASI: ganti isinya dengan find_csvs() + detect_period_type()
        dari app_gui. Bentuk kembaliannya sengaja dibuat sama.
    """
    rows, problems = [], []
    if not input_dir or not os.path.isdir(input_dir):
        return rows, ["Folder input belum dipilih."]
    files = sorted(f for f in os.listdir(input_dir) if f.lower().endswith(".csv"))
    if not files:
        return rows, ["Tidak ada file .csv di folder ini."]

    periods, techs = set(), set()
    for f in files:
        up = f.upper()
        tech = ("4G SF" if "_SF" in up else "4G XL" if "4G" in up else
                "2G" if "2G" in up else "5G" if "5G" in up else "?")
        period = ("BUSY HOUR" if "BUSY" in up or "_BH" in up else
                  "HOURLY" if "HOURLY" in up else
                  "DAILY" if "DAILY" in up else
                  "WEEKLY" if "WEEKLY" in up else "?")
        try:
            with open(os.path.join(input_dir, f), encoding="utf-8",
                      errors="replace") as fh:
                n = sum(1 for _ in fh) - 1
        except Exception:
            n = -1
        rows.append({"file": f, "tech": tech, "period": period, "rows": n})
        if tech != "?":
            techs.add(tech)
        if period != "?":
            periods.add(period)

    if len(periods) > 1:
        problems.append(
            f"⚠ Folder memuat lebih dari satu periode ({', '.join(sorted(periods))}). "
            "Data hourly akan kehilangan kolom Hour bila digabung dengan daily. "
            "Pisahkan per folder.")
    if "4G XL" in techs and "4G SF" not in techs:
        problems.append(
            "⚠ Ada 4G XL tapi tidak ada 4G SF. Kalau request ini semestinya "
            "mencakup Smartfren, bagian SF-nya tertinggal.")
    if "4G SF" in techs and "4G XL" not in techs:
        problems.append("⚠ Ada 4G SF tapi tidak ada 4G XL.")
    if not techs:
        problems.append("⚠ Tidak ada file yang bisa dikenali teknologinya.")
    return rows, problems


# ════════════════════════════════════════════════════════════════════════════
#  Halaman
# ════════════════════════════════════════════════════════════════════════════

class Page(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=BG)
        self.app = app

    def head(self, title, subtitle):
        tk.Label(self, text=title, bg=BG, fg=FG, font=F_TITLE,
                 anchor="w").pack(fill="x")
        tk.Label(self, text=subtitle, bg=BG, fg=FG_DIM, font=F_BODY,
                 anchor="w", justify="left", wraplength=780).pack(
                     fill="x", pady=(4, 16))


class DailyPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("Proses Harian", "Tarik data dari PMOWS, lalu proses di sini.")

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
                                lambda v: app.save_pref("output", v), last=True)
        self.p_output.pack(fill="x")

        det = Card(self, title="Terdeteksi di folder input")
        det.pack(fill="x", pady=(12, 0))
        self._build_table(det.inner)
        self.msg = MessageBox(det.inner)
        self.msg.pack(fill="x")

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", pady=12)
        Btn(bar, "Proses", self._run, primary=True, bg=BG).pack(side="left")
        Btn(bar, "Periksa ulang", self._refresh, bg=BG).pack(side="left", padx=8)

        logc = Card(self)
        logc.pack(fill="both", expand=True)
        tk.Label(logc.inner, text="LOG", bg=BG_CARD, fg=FG_DIM, font=F_SMALL_B,
                 anchor="w").pack(fill="x", pady=(0, 6))
        self.log = tk.Text(logc.inner, bg=BG_LOG, fg=FG, font=F_LOG, relief="flat",
                           bd=0, wrap="word", height=8, insertbackground=FG,
                           highlightbackground=BORDER, highlightthickness=1)
        self.log.pack(fill="both", expand=True)
        for tag, col in (("info", FG), ("ok", OK), ("warn", WARN), ("dim", FG_DIM)):
            self.log.tag_config(tag, foreground=col)
        self.log.config(state="disabled")

        if self.p_input.value:
            self._refresh()
        else:
            self.msg.show("✓ Siap diproses.")

    def _build_table(self, parent):
        hdr = tk.Frame(parent, bg=BG_INPUT, height=ROW_H)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        for w, t, anc in ((COL_ROWS, "BARIS", "e"), (COL_PERIOD, "PERIODE", "w"),
                          (COL_TECH, "TEKNOLOGI", "w")):
            c = tk.Frame(hdr, bg=BG_INPUT, width=w)
            c.pack(side="right", fill="y"); c.pack_propagate(False)
            tk.Label(c, text=t, bg=BG_INPUT, fg=FG_DIM, font=F_SMALL_B,
                     anchor=anc).pack(fill="both", expand=True,
                                      padx=(0, CELL_PAD) if anc == "e" else 0)
        tk.Label(hdr, text="FILE", bg=BG_INPUT, fg=FG_DIM, font=F_SMALL_B,
                 anchor="w").pack(side="left", fill="both", expand=True,
                                  padx=(CELL_PAD, 0))
        self.tbody = tk.Frame(parent, bg=BG_CARD)
        self.tbody.pack(fill="x")

    def _add_row(self, r):
        row = tk.Frame(self.tbody, bg=BG_CARD, height=ROW_H)
        row.pack(fill="x")
        row.pack_propagate(False)
        vals = ((COL_ROWS, f"{r['rows']:,}" if r["rows"] >= 0 else "?", "e"),
                (COL_PERIOD, r["period"], "w"), (COL_TECH, r["tech"], "w"))
        for w, t, anc in vals:
            c = tk.Frame(row, bg=BG_CARD, width=w)
            c.pack(side="right", fill="y"); c.pack_propagate(False)
            tk.Label(c, text=t, bg=BG_CARD, fg=FG_DIM, font=F_BODY,
                     anchor=anc).pack(fill="both", expand=True,
                                      padx=(0, CELL_PAD) if anc == "e" else 0)
        tk.Label(row, text=r["file"], bg=BG_CARD, fg=FG, font=F_BODY,
                 anchor="w").pack(side="left", fill="both", expand=True,
                                  padx=(CELL_PAD, 0))
        hline(self.tbody)

    def _on_input(self, v):
        self.app.save_pref("input", v)
        self._refresh()

    def _refresh(self):
        for w in self.tbody.winfo_children():
            w.destroy()
        rows, problems = preflight_scan(self.p_input.value)
        for r in rows:
            self._add_row(r)
        if problems:
            self.msg.show(problems, warn=True)
        else:
            self.msg.show("✓ Siap diproses.")

    def _log(self, text, kind="info"):
        self.log.config(state="normal")
        self.log.insert("end", text + "\n", kind)
        self.log.see("end")
        self.log.config(state="disabled")

    def _run(self):
        self._log("Memulai...", "dim")
        self.app.set_status("Memproses...", busy=True)
        # >>> INTEGRASI: jalankan run_processing() di thread, kirim lewat queue.
        self.after(600, lambda: (
            self._log("Prototipe — pipeline belum tersambung.", "warn"),
            self.app.set_status("Selesai (prototipe)", busy=False)))


class RequestPage(Page):
    STEPS = [("Daftar site dari RNO", True),
             ("Generate TQL (2G / 4G XL / 4G SF)", True),
             ("Tempel TQL ke PMOWS, atur waktu, download", False),
             ("Proses lewat gRawDataTools", False),
             ("Proses di sini", True)]

    def __init__(self, master, app):
        super().__init__(master, app)
        self.head("Request RNO",
                  "Lima langkah. Dua di antaranya di luar app — dicentang "
                  "manual supaya tidak terlewat.")
        self.vars = []

        card = Card(self)
        card.pack(fill="x")
        for i, (text, in_app) in enumerate(self.STEPS, 1):
            row = tk.Frame(card.inner, bg=BG_CARD, height=ROW_H)
            row.pack(fill="x")
            row.pack_propagate(False)
            v = tk.IntVar(); self.vars.append(v)
            tk.Checkbutton(row, variable=v, bg=BG_CARD, fg=FG, bd=0,
                           selectcolor=BG_INPUT, activebackground=BG_CARD,
                           highlightthickness=0,
                           command=self._sync).pack(side="left")
            tk.Label(row, text=f"{i}.", bg=BG_CARD, fg=FG_DIM, font=F_BODY,
                     width=3, anchor="w").pack(side="left")

            tag = tk.Frame(row, bg=TAG_APP if in_app else TAG_MAN)
            tag.pack(side="right", padx=(8, 0))
            tk.Label(tag, text="di app" if in_app else "manual / di luar app",
                     bg=BG_CARD, fg=ACCENT if in_app else WARN, font=F_TAG,
                     padx=8, pady=3).pack(padx=1, pady=1)

            tk.Label(row, text=text, bg=BG_CARD, fg=FG, font=F_BODY,
                     anchor="w").pack(side="left", fill="both", expand=True)
            if i < len(self.STEPS):
                hline(card.inner)

        sites = Card(self, title="Daftar site (satu per baris)")
        sites.pack(fill="both", expand=True, pady=(12, 0))
        self.sites = tk.Text(sites.inner, bg=BG_INPUT, fg=FG, font=F_LOG,
                             relief="flat", bd=0, height=6, insertbackground=FG,
                             highlightbackground=BORDER, highlightthickness=1)
        self.sites.pack(fill="both", expand=True)

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", pady=(12, 0))
        Btn(bar, "Generate TQL", self._tql, primary=True, bg=BG).pack(side="left")
        self.hint = tk.Label(bar, text="", bg=BG, fg=WARN, font=F_BODY)
        self.hint.pack(side="left", padx=12)

    def _sync(self):
        done = sum(v.get() for v in self.vars)
        self.app.set_status(f"Request: {done}/{len(self.STEPS)} langkah selesai")

    def _tql(self):
        # >>> INTEGRASI: generate_tql(sites, cache_path). Tampilkan tiga blok
        #     terpisah (2G / 4G XL / 4G SF) masing-masing dengan tautan "salin",
        #     lalu peringatan site tanpa padanan SF dari patch TQL.
        self.hint.config(text="Prototipe — belum tersambung ke generate_tql().")


class ListPage(Page):
    def __init__(self, master, app, title, subtitle, items, dim=False):
        super().__init__(master, app)
        self.head(title, subtitle)
        for name, desc in items:
            c = Card(self, padx=CARD_PAD, pady=12)
            c.pack(fill="x", pady=(0, 8))
            row = tk.Frame(c.inner, bg=BG_CARD)
            row.pack(fill="x")
            Btn(row, "Buka").pack(side="right")
            left = tk.Frame(row, bg=BG_CARD)
            left.pack(side="left", fill="x", expand=True)
            tk.Label(left, text=name, bg=BG_CARD, fg=FG_DIM if dim else FG,
                     font=F_CARD, anchor="w").pack(fill="x")
            tk.Label(left, text=desc, bg=BG_CARD, fg=FG_DIM, font=F_BODY,
                     anchor="w").pack(fill="x", pady=(2, 0))


TOOLS = [("TQL Generator", "Konversi daftar site jadi query PMOWS"),
         ("Generate Input PRS 5G", "Dari master NRCell + GNB"),
         ("Processor 5G", "Trend 5G dengan referensi Rinjani"),
         ("Build SiteRef", "Bangun cache dari builder v11"),
         ("KPI Dictionary", "Alias nama KPI")]

ARCHIVE = [("Data Library", "Import Excel ke store Parquet"),
           ("RNO Request", "Query dari store Parquet — butuh Data Library terisi"),
           ("MOCN Lookup", "Resolusi Before/After/Transition per baris"),
           ("Export History", "Riwayat & backup bundle")]


# ════════════════════════════════════════════════════════════════════════════
#  Shell
# ════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    NAV = ["Harian", "Request", "Alat", "Arsip"]

    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1080x720")
        self.minsize(940, 620)
        self.configure(bg=BG)
        self.prefs = self._load_prefs()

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
        self.pbar = ttk.Progressbar(status, mode="indeterminate", length=160)

        self.container = tk.Frame(body, bg=BG)
        self.container.pack(fill="both", expand=True, padx=PAD_X, pady=PAD_Y)

        self.pages, self.navbtns = {}, {}
        for name in self.NAV:
            b = tk.Label(rail, text=name, bg=BG_RAIL, fg=FG_DIM, font=F_BODY,
                         anchor="w", padx=20, pady=9, cursor="hand2")
            b.pack(fill="x")
            b.bind("<Button-1>", lambda e, n=name: self.show(n))
            self.navbtns[name] = b

        self.pages["Harian"] = DailyPage(self.container, self)
        self.pages["Request"] = RequestPage(self.container, self)
        self.pages["Alat"] = ListPage(
            self.container, self, "Alat",
            "Kumpulan alat yang dipakai di luar alur harian.", TOOLS)
        self.pages["Arsip"] = ListPage(
            self.container, self, "Arsip",
            "Fitur ini tidak dipakai dalam alur harian. Tetap berfungsi "
            "seperti biasa, hanya dipindah ke sini agar layar utama tidak penuh.",
            ARCHIVE, dim=True)
        self.show("Harian")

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
            pass

    def show(self, name):
        for p in self.pages.values():
            p.pack_forget()
        for n, b in self.navbtns.items():
            b.config(bg=BG_CARD if n == name else BG_RAIL,
                     fg=FG if n == name else FG_DIM)
        self.pages[name].pack(fill="both", expand=True)

    def set_status(self, text, busy=False):
        self.status.config(text=text)
        if busy:
            self.pbar.pack(side="right", padx=PAD_X)
            self.pbar.start(12)
        else:
            self.pbar.stop()
            self.pbar.pack_forget()


if __name__ == "__main__":
    App().mainloop()
