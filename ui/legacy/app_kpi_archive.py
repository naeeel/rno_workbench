# [F1] dipindah dari arsip_kpi_pmows/app_kpi_archive.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
app_kpi_archive.py — GUI untuk pipeline arsip KPI PMOWS
========================================================

Tiga tab saja, dipisah berdasarkan SIAPA yang memakainya:

    KPI          semua yang dibutuhkan RNO untuk menjawab pertanyaan KPI —
                 satu layar, tanpa berpindah tab
    Data         memasukkan data ke arsip dan memeriksa isinya (tugas Naels)
    Pengaturan   folder, katalog indikator, pemeriksaan modul

File PMOWS dan workbook SSV masuk lewat panel yang sama; jenisnya dikenali
otomatis, jadi tidak ada lagi dua tab ingest yang harus dipilih sendiri.

Membungkus modul yang sudah ada, bukan menduplikasi logikanya:
    build_indicator_catalog.py / pmows_ingest.py / ssv_reader.py / pmows_query.py

Jalankan:  python app_kpi_archive.py
Butuh   :  pandas, duckdb, pyarrow, openpyxl  (pyxlsb kalau membaca .xlsb)
"""

from __future__ import annotations

import io
import json
import queue
import sys
import threading
import traceback
from contextlib import contextmanager, redirect_stderr, redirect_stdout
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

APP_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(APP_DIR))

# Backend string berbasis Arrow di pandas terbukti membuat proses crash saat
# DataFrame dibangun dari thread pekerja (segfault di string_arrow). Query di
# app ini semuanya berjalan di thread, jadi backend itu dimatikan.
try:  # pragma: no cover - tergantung versi pandas
    import pandas as _pd

    _pd.set_option("future.infer_string", False)
except Exception:
    pass

from ui.legacy.chart_view import ChartCanvas
from core.archive.ingest import looks_like_ssv  # satu definisi, dipakai GUI dan runner

SETTINGS_PATH = APP_DIR / "app_settings.json"
APP_VERSION = "v0.7"

from ui.legacy import theme as T
from ui.legacy.date_picker import DateEntry

BG = T.BG
BG_CARD = T.BG_CARD
BG_INPUT = T.BG_INPUT
BG_LIST = T.BG_LIST
FG = T.FG
FG_DIM = T.FG_DIM
ACCENT = T.ACCENT
ON_ACCENT = T.ON_ACCENT
OK = T.OK
WARN = T.WARN
ERR = T.ERR
BORDER = T.BORDER
FONT = T.FONT
FONT_BOLD = T.FONT_BOLD
FONT_MONO = T.FONT_MONO
FONT_TITLE = T.FONT_TITLE

TECHS = ["4G_XL", "4G_SF", "2G", "5G"]
GRAINS = ["1H", "1d", "BH"]

# Tampilan di tab KPI -> (grain yang dipakai, sumbu waktu)
VIEWS: dict[str, tuple[str, str]] = {
    "Per tanggal": ("", "date"),      # grain mengikuti pilihan pengguna
    "Per jam": ("1H", "time"),        # deret waktu penuh, butuh data hourly
    "Profil 24 jam": ("1H", "hour"),  # 24 baris, jam 0..23
}


def load_settings() -> dict:
    try:
        return json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_settings(data: dict) -> None:
    try:
        SETTINGS_PATH.write_text(json.dumps(data, indent=2), encoding="utf-8")
    except Exception:
        pass


# --------------------------------------------------------------------------
# Komponen dasar
# --------------------------------------------------------------------------
class Card(tk.Frame):
    def __init__(self, master, title: str, **kwargs):
        super().__init__(master, bg=BG_CARD, highlightbackground=BORDER,
                         highlightthickness=1, **kwargs)
        if title:
            tk.Label(self, text=title, bg=BG_CARD, fg=ACCENT, font=FONT_BOLD,
                     anchor="w").pack(fill="x", padx=8, pady=(6, 2))
        self.body = tk.Frame(self, bg=BG_CARD)
        self.body.pack(fill="both", expand=True, padx=8, pady=(0 if title else 6, 6))


class Button(tk.Button):
    #: Semua tombol primer didaftarkan supaya bisa dinonaktifkan bersamaan
    #: saat ada proses berjalan — mencegah pengguna menumpuk pekerjaan yang
    #: sama beberapa kali karena tidak ada tanda apa pun berubah.
    registry: list = []

    def __init__(self, master, text: str, command=None, primary: bool = False, **kwargs):
        super().__init__(
            master, text=text, command=command, font=FONT,
            bg=ACCENT if primary else T.BG_BUTTON,
            fg=ON_ACCENT if primary else FG,
            activebackground=T.ACCENT_HOVER if primary else BORDER,
            activeforeground=ON_ACCENT if primary else FG,
            disabledforeground=T.FG_MUTED,
            relief="flat", bd=0, padx=12, pady=4, cursor="hand2", **kwargs,
        )
        if primary:
            Button.registry.append(self)


def entry(master, textvariable, width: int) -> tk.Entry:
    return tk.Entry(master, textvariable=textvariable, font=FONT_MONO, width=width,
                    bg=BG_INPUT, fg=FG, insertbackground=FG, relief="flat",
                    highlightthickness=1, highlightbackground=BORDER,
                    highlightcolor=ACCENT)


def check(master, text, variable, colour=FG) -> tk.Checkbutton:
    return tk.Checkbutton(master, text=text, variable=variable, bg=BG_CARD, fg=colour,
                          selectcolor=BG_INPUT, font=FONT, activebackground=BG_CARD,
                          activeforeground=colour, highlightthickness=0, bd=0)


def label(master, text, colour=FG) -> tk.Label:
    return tk.Label(master, text=text, bg=BG_CARD, fg=colour, font=FONT)


class PathRow(tk.Frame):
    def __init__(self, master, title: str, kind: str = "dir", width: int = 60):
        super().__init__(master, bg=BG_CARD)
        self.kind = kind
        tk.Label(self, text=title, bg=BG_CARD, fg=FG, font=FONT,
                 width=17, anchor="w").pack(side="left")
        self.var = tk.StringVar()
        entry(self, self.var, width).pack(side="left", padx=(0, 6), ipady=3)
        Button(self, "Pilih", self.browse).pack(side="left")

    def browse(self) -> None:
        current = self.var.get() or str(APP_DIR)
        chosen = (filedialog.askdirectory(initialdir=current) if self.kind == "dir"
                  else filedialog.askopenfilename(initialdir=current))
        if chosen:
            self.var.set(chosen)

    def get(self) -> str:
        return self.var.get().strip()

    def set(self, value: str) -> None:
        self.var.set(value or "")


class LogView(tk.Frame):
    """Log penuh apa adanya. Baris [catatan], [alias], dan [TOLAK] justru inti."""

    def __init__(self, master, height: int = 16):
        super().__init__(master, bg=BG_CARD)
        self.text = tk.Text(self, height=height, bg=BG_LIST, fg=FG, font=FONT_MONO,
                            relief="flat", wrap="none", insertbackground=FG,
                            highlightthickness=1, highlightbackground=BORDER)
        scroll_y = ttk.Scrollbar(self, orient="vertical", command=self.text.yview)
        scroll_x = ttk.Scrollbar(self, orient="horizontal", command=self.text.xview)
        self.text.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.text.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        for tag, colour in (("ok", OK), ("warn", WARN), ("err", ERR),
                            ("dim", FG_DIM), ("hdr", ACCENT)):
            self.text.tag_configure(tag, foreground=colour)

    @staticmethod
    def _tag_for(line: str) -> str:
        lowered = line.lower()
        if any(key in lowered for key in ("[tolak]", "[gagal]", "traceback", "error")):
            return "err"
        if any(key in lowered for key in ("[catatan]", "[alias]", "parsial",
                                          "kosong", "tidak ada", "dilewati")):
            return "warn"
        if any(key in lowered for key in ("[tulis]", "berhasil", "[ok]")):
            return "ok"
        if line.startswith("==="):
            return "hdr"
        if line.startswith(("  ", "[")):
            return "dim"
        return ""

    def write(self, chunk: str) -> None:
        for line in chunk.splitlines(keepends=True):
            self.text.insert("end", line, self._tag_for(line))
        self.text.see("end")

    def clear(self) -> None:
        self.text.delete("1.0", "end")


class Table(tk.Frame):
    def __init__(self, master, height: int = 14):
        super().__init__(master, bg=BG_CARD)
        self.tree = ttk.Treeview(self, show="headings", height=height)
        scroll_y = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        scroll_x = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.tree.tag_configure("odd", background=T.BG_ALT)
        self.tree.tag_configure("warn", foreground=WARN, background=T.WARN_BG)
        self.frame = None

    @staticmethod
    def _cell(value) -> str:
        """NaN tampil kosong — kolom num/den memang tidak terisi untuk metrik
        skalar, dan tulisan 'nan' terbaca seperti sebuah nilai."""
        if value is None:
            return ""
        if isinstance(value, float):
            if value != value:  # NaN
                return ""
            return f"{value:,.4f}".rstrip("0").rstrip(".")
        return str(value)

    def show(self, frame) -> None:
        self.frame = frame
        self.tree.delete(*self.tree.get_children())
        columns = list(frame.columns)
        self.tree["columns"] = columns
        for name in columns:
            self.tree.heading(name, text=name)
            longest = frame[name].astype(str).str.len().max() if len(frame) else 0
            longest = 0 if longest != longest else int(longest or 0)
            width = max(80, min(280, max(longest, len(str(name))) * 8 + 24))
            self.tree.column(name, width=width, anchor="w", stretch=False)
        for index, (_, row) in enumerate(frame.iterrows()):
            values = [self._cell(value) for value in row.tolist()]
            tags = ["odd"] if index % 2 else []
            if "status" in columns and str(row.get("status", "")).strip():
                tags.append("warn")
            self.tree.insert("", "end", values=values, tags=tuple(tags))


# --------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Arsip KPI PMOWS — {APP_VERSION}")
        self.geometry("1340x860")
        self.minsize(1100, 720)
        self.configure(bg=BG)
        self.settings = load_settings()
        self.queue: queue.Queue = queue.Queue()
        self.busy = False
        # Dipakai untuk membatalkan pekerjaan yang sedang berjalan. Diperiksa
        # DI ANTARA berkas, bukan di tengah pembacaan satu berkas — pandas
        # tidak bisa disela saat sedang membaca.
        self.cancel = threading.Event()
        self.results: dict[str, object] = {}
        self.inventory = None

        self._style()
        self._build()
        self._restore()
        self.after(80, self._drain)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(300, self._refresh_inventory)

    # ---------------------------------------------------------------- style
    def _style(self) -> None:
        T.apply(self)

    def combo(self, master, variable, values, width, readonly=True, on_change=None):
        widget = ttk.Combobox(master, textvariable=variable, width=width,
                              values=values, state="readonly" if readonly else "normal")
        if on_change:
            widget.bind("<<ComboboxSelected>>", lambda _event: on_change())
        return widget

    # ---------------------------------------------------------------- build
    def _build(self) -> None:
        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", padx=10, pady=(8, 4))
        tk.Label(bar, text="Arsip KPI PMOWS", bg=BG, fg=FG,
                 font=FONT_TITLE).pack(side="left")
        self.lbl_inventory = tk.Label(bar, text="", bg=BG, fg=FG_DIM, font=FONT)
        self.lbl_inventory.pack(side="left", padx=16)
        self.status = tk.Label(bar, text="siap", bg=BG, fg=FG_DIM, font=FONT)
        self.status.pack(side="right")
        # Bar indeterminate: lama tiap pekerjaan tidak diketahui di muka
        # (jumlah berkas, ukuran arsip, dan kecepatan disk berbeda-beda),
        # jadi yang jujur adalah menandai "sedang berjalan", bukan persentase
        # palsu. Rincian langkahnya tetap muncul di panel log.
        self.progress = ttk.Progressbar(bar, mode="indeterminate", length=120)
        self.btn_cancel = tk.Button(
            bar, text="Batalkan", font=FONT, command=self._request_cancel,
            bg=T.BG_BUTTON, fg=ERR, activebackground=BORDER, activeforeground=ERR,
            relief="flat", bd=0, padx=12, pady=3, cursor="hand2")

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab)

        self._tab_kpi()
        self._tab_ssh()
        self._tab_data()
        self._tab_settings()

    # ------------------------------------------------------------- tab KPI
    def _tab_kpi(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="KPI")

        card = Card(page, "")
        card.pack(fill="x", padx=8, pady=8)

        line1 = tk.Frame(card.body, bg=BG_CARD)
        line1.pack(fill="x", pady=3)
        self.v_view = tk.StringVar(value="Per tanggal")
        label(line1, "tampilan").pack(side="left")
        self.combo(line1, self.v_view, list(VIEWS), 14,
                   on_change=self._on_view_change).pack(side="left", padx=(4, 16))
        self.v_tech = tk.StringVar(value="4G_XL")
        label(line1, "tech").pack(side="left")
        self.cb_tech = self.combo(line1, self.v_tech, TECHS, 10,
                                  on_change=self._on_scope_change)
        self.cb_tech.pack(side="left", padx=(4, 16))
        self.v_grain = tk.StringVar(value="1H")
        self.lbl_grain = label(line1, "sumber")
        self.lbl_grain.pack(side="left")
        self.cb_grain = self.combo(line1, self.v_grain, GRAINS, 8,
                                   on_change=self._on_scope_change)
        self.cb_grain.pack(side="left", padx=(4, 16))
        self.lbl_scope = label(line1, "", FG_DIM)
        self.lbl_scope.pack(side="left")

        line2 = tk.Frame(card.body, bg=BG_CARD)
        line2.pack(fill="x", pady=3)
        label(line2, "metrik").pack(side="left")
        self.v_metric = tk.StringVar()
        self.cb_metric = self.combo(line2, self.v_metric, [], 54, readonly=False)
        self.cb_metric.pack(side="left", padx=(4, 8))
        label(line2, "agg skalar", FG_DIM).pack(side="left")
        self.v_agg = tk.StringVar(value="sum")
        self.combo(line2, self.v_agg, ["sum", "avg"], 7).pack(side="left", padx=(4, 16))
        label(line2, "group by", FG_DIM).pack(side="left")
        self.v_by = tk.StringVar()
        self.combo(line2, self.v_by, ["", "cluster", "site_id", "band", "entity",
                                      "operator", "source", "site_source",
                                      "cluster site_id", "site_id band"], 15).pack(side="left",
                                                                          padx=(4, 14))
        label(line2, "maks seri", T.FG_DIM).pack(side="left")
        self.v_max_series = tk.StringVar(value="12")
        self.combo(line2, self.v_max_series, ["6", "12", "20", "40", "semua"], 7,
                   on_change=self._redraw_chart).pack(side="left", padx=4)

        line3 = tk.Frame(card.body, bg=BG_CARD)
        line3.pack(fill="x", pady=3)
        self.v_start, self.v_end = tk.StringVar(), tk.StringVar()
        self.v_site, self.v_band = tk.StringVar(), tk.StringVar()
        label(line3, "dari").pack(side="left")
        self.de_start = DateEntry(line3, self.v_start)
        self.de_start.pack(side="left", padx=(4, 14))
        label(line3, "sampai").pack(side="left")
        self.de_end = DateEntry(line3, self.v_end)
        self.de_end.pack(side="left", padx=(4, 14))
        # site_id dan band: bisa dipilih dari daftar ATAU diketik sebagian,
        # seperti kotak filter di Excel. Daftarnya diisi dari isi arsip.
        label(line3, "cluster").pack(side="left")
        self.v_cluster = tk.StringVar()
        self.cb_cluster = self.combo(line3, self.v_cluster, [], 14, readonly=False)
        self.cb_cluster.pack(side="left", padx=(4, 14))
        label(line3, "site_id").pack(side="left")
        self.cb_site = self.combo(line3, self.v_site, [], 16, readonly=False)
        self.cb_site.pack(side="left", padx=(4, 14))
        self.cb_site.bind("<KeyRelease>", self._filter_site_list)
        label(line3, "band").pack(side="left")
        self.cb_band = self.combo(line3, self.v_band, [], 9, readonly=False)
        self.cb_band.pack(side="left", padx=(4, 14))
        self.lbl_site_count = label(line3, "", T.FG_MUTED)
        self.lbl_site_count.pack(side="left")
        Button(line3, "Jalankan", self._run_query, primary=True).pack(side="right")
        Button(line3, "Ekspor…", lambda: self._export("kpi")).pack(side="right", padx=6)

        line4 = tk.Frame(card.body, bg=BG_CARD)
        line4.pack(fill="x", pady=(6, 2))
        label(line4, "laporan", FG_DIM).pack(side="left")
        Button(line4, "+ metrik ini", self._report_add).pack(side="left", padx=(6, 4))
        Button(line4, "− hapus", self._report_remove).pack(side="left", padx=(0, 4))
        Button(line4, "Kosongkan", self._report_clear).pack(side="left")
        Button(line4, "Buat laporan Excel…", self._build_report,
               primary=True).pack(side="right")
        Button(line4, "Flash report…", self._build_flash,
               primary=True).pack(side="right", padx=(0, 6))
        self.v_flash_semua = tk.BooleanVar(value=True)
        tk.Checkbutton(line4, text="flash: semua KPI di arsip",
                       variable=self.v_flash_semua, bg=BG_CARD, fg=FG_DIM,
                       selectcolor=BG_INPUT, activebackground=BG_CARD,
                       activeforeground=FG, font=FONT, bd=0,
                       highlightthickness=0).pack(side="right", padx=(0, 10))

        self.report_box = tk.Listbox(card.body, height=3, bg=BG_LIST, fg=FG,
                                     font=FONT_MONO, relief="flat",
                                     selectbackground=ACCENT, selectforeground=ON_ACCENT,
                                     highlightthickness=1, highlightbackground=BORDER)
        self.report_box.pack(fill="x", pady=(0, 2))

        result_card = Card(page, "Hasil")
        result_card.pack(fill="both", expand=True, padx=8, pady=(0, 4))
        # Grafik dan Tabel adalah dua tampilan dari hasil yang SAMA, jadi
        # ditaruh di notebook kecil di dalam kartu ini — bukan tab tingkat atas.
        self.result_view = ttk.Notebook(result_card.body, style="Sub.TNotebook")
        self.result_view.pack(fill="both", expand=True)

        chart_page = tk.Frame(self.result_view, bg=BG_CARD)
        self.result_view.add(chart_page, text="Grafik")
        self.chart_kpi = ChartCanvas(chart_page, height=300)
        self.chart_kpi.pack(fill="both", expand=True, padx=2, pady=2)

        table_page = tk.Frame(self.result_view, bg=BG_CARD)
        self.result_view.add(table_page, text="Tabel")
        self.tbl_kpi = Table(table_page, height=14)
        self.tbl_kpi.pack(fill="both", expand=True, padx=2, pady=2)

        log_card = Card(page, "Catatan")
        log_card.pack(fill="x", padx=8, pady=(0, 8))
        self.log_kpi = LogView(log_card.body, height=6)
        self.log_kpi.pack(fill="both", expand=True)

    # ------------------------------------------------------------- tab SSH
    def _tab_ssh(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="SSH Report")

        info = Card(page, "Draf sheet 4G KPI")
        info.pack(fill="x", padx=8, pady=8)
        tk.Label(
            info.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
            text=("Menghasilkan DRAF, bukan laporan final. Angka Before/After per "
                  "sektor diisi dari arsip, vonis dihitung dari ambang yang tertulis "
                  "di laporan contoh.\nVonis itu USULAN: pada laporan contoh yang "
                  "diperiksa, 33 dari 199 sel tidak mengikuti ambangnya sendiri — "
                  "sebagian memang keputusan manusia.\nDraf menyediakan kolom "
                  "Override dan Alasan; periksa dulu sebelum dipakai."),
        ).pack(fill="x")

        card = Card(page, "Masukan")
        card.pack(fill="x", padx=8, pady=(0, 4))

        self.p_ssh_sample = PathRow(card.body, "Profil / laporan contoh", "file")
        self.p_ssh_sample.pack(fill="x", pady=2)
        self.p_ssh_mapping = PathRow(card.body, "Tabel pemetaan", "file")
        self.p_ssh_mapping.pack(fill="x", pady=2)
        tk.Label(card.body, justify="left", bg=BG_CARD, fg=T.FG_MUTED,
                 font=T.FONT_SMALL, anchor="w",
                 text=("Sumber daftar KPI, ambang, dan level evaluasi — bukan data. "
                       "Pilih berkas PROFIL (.csv) kalau sudah ada; ambangnya bisa "
                       "disunting di sana.\nLaporan .xlsx juga bisa langsung "
                       "ditunjuk, tapi berkasnya ratusan MB padahal yang diambil "
                       "cuma 34 baris.\nBuat profil sekali dengan: "
                       "python ssh_profile.py --contoh laporan_lama.xlsx "
                       "--out profil_EXP.csv"),
                 ).pack(fill="x", pady=(2, 6))

        line = tk.Frame(card.body, bg=BG_CARD)
        line.pack(fill="x", pady=3)
        label(line, "tech").pack(side="left")
        self.v_ssh_tech = tk.StringVar(value="4G_XL")
        self.combo(line, self.v_ssh_tech, TECHS, 10).pack(side="left", padx=(4, 14))
        label(line, "sumber").pack(side="left")
        self.v_ssh_grain = tk.StringVar(value="1d")
        self.combo(line, self.v_ssh_grain, GRAINS, 8).pack(side="left", padx=(4, 14))
        label(line, "site_id").pack(side="left")
        self.v_ssh_site = tk.StringVar()
        entry(line, self.v_ssh_site, 18).pack(side="left", padx=(4, 14), ipady=3)

        line2 = tk.Frame(card.body, bg=BG_CARD)
        line2.pack(fill="x", pady=3)
        self.v_ssh_b1, self.v_ssh_b2 = tk.StringVar(), tk.StringVar()
        self.v_ssh_a1, self.v_ssh_a2 = tk.StringVar(), tk.StringVar()
        label(line2, "Before").pack(side="left")
        self.de_ssh_b1 = DateEntry(line2, self.v_ssh_b1)
        self.de_ssh_b1.pack(side="left", padx=(4, 4))
        label(line2, "s/d").pack(side="left")
        self.de_ssh_b2 = DateEntry(line2, self.v_ssh_b2)
        self.de_ssh_b2.pack(side="left", padx=(4, 18))
        label(line2, "After").pack(side="left")
        self.de_ssh_a1 = DateEntry(line2, self.v_ssh_a1)
        self.de_ssh_a1.pack(side="left", padx=(4, 4))
        label(line2, "s/d").pack(side="left")
        self.de_ssh_a2 = DateEntry(line2, self.v_ssh_a2)
        self.de_ssh_a2.pack(side="left", padx=(4, 14))
        Button(line2, "Buat draf", self._run_ssh, primary=True).pack(side="right")

        log_card = Card(page, "Log")
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_ssh = LogView(log_card.body, height=18)
        self.log_ssh.pack(fill="both", expand=True)

    def _run_ssh(self) -> None:
        sample = self.p_ssh_sample.get()
        mapping = self.p_ssh_mapping.get() or str(APP_DIR / "kpi_mapping_4g.csv")
        if not sample or not Path(sample).exists():
            messagebox.showwarning("Profil belum dipilih",
                                   "Pilih berkas profil (.csv) atau satu laporan SSH "
                                   "lama sebagai sumber daftar KPI dan ambangnya.")
            return
        if not Path(mapping).exists():
            messagebox.showwarning("Tabel pemetaan tidak ada",
                                   f"Tidak menemukan {mapping}.")
            return
        windows = [self.v_ssh_b1.get(), self.v_ssh_b2.get(),
                   self.v_ssh_a1.get(), self.v_ssh_a2.get()]
        if not all(windows):
            messagebox.showwarning("Rentang belum lengkap",
                                   "Isi rentang Before dan After.")
            return
        if windows[0] > windows[1] or windows[2] > windows[3]:
            messagebox.showwarning(
                "Rentang terbalik",
                "Tanggal awal melewati tanggal akhir. Periksa lagi rentang "
                "Before dan After.")
            return
        if windows[2] < windows[1]:
            # Bukan kesalahan mutlak — laporan bisa saja memakai jendela
            # bertumpuk — tapi hampir selalu salah isi, jadi ditanyakan.
            if not messagebox.askyesno(
                "After mendahului Before",
                f"Rentang After ({windows[2]}) mulai sebelum Before berakhir "
                f"({windows[1]}).\n\nBiasanya ini salah isi. Tetap lanjutkan?"):
                return
        from core.archive import query as pq
        if pq.archive_is_empty(Path(self.p_archive.get())):
            messagebox.showwarning(
                "Arsip kosong",
                "Belum ada data di arsip, jadi draf tidak bisa diisi.\n\n"
                "Masukkan tarikan PMOWS lebih dulu lewat tab Data.")
            return

        archive = Path(self.p_archive.get())
        out_dir = Path(self.p_output.get() or APP_DIR / "output")
        out_dir.mkdir(parents=True, exist_ok=True)
        default = f"Draf_SSH_{self.v_ssh_site.get() or 'semua'}.xlsx"
        target = filedialog.asksaveasfilename(
            initialdir=str(out_dir), initialfile=default, defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not target:
            return

        tech, grain = self.v_ssh_tech.get(), self.v_ssh_grain.get()
        site = self.v_ssh_site.get() or None
        cancel = self.cancel
        before = (windows[0], windows[1])
        after = (windows[2], windows[3])

        def work():
            from core.ssh import draft as ssh_draft
            baris, sectors, belum = ssh_draft.build(
                archive, Path(sample), Path(mapping), before, after, site,
                tech, grain, should_cancel=cancel.is_set)
            if not sectors:
                print("Tidak ada data di arsip untuk cakupan itu.")
                print("Periksa rentang tanggal, filter site, dan pilihan sumber.")
                return None
            path, counts = ssh_draft.write(baris, sectors, belum, Path(target), {
                "site": site, "before": before, "after": after})
            total = sum(1 for b in baris if "kategori" not in b)
            kosong = sum(1 for b in baris if "kategori" not in b
                         and not b.get("belum") and not b.get("before")
                         and not b.get("after"))
            print(f"Sektor terdeteksi : {[int(s) for s in sectors]}")
            print(f"Baris KPI         : {total}")
            print(f"  terisi          : {total - counts['belum']}")
            print(f"  belum dipetakan : {counts['belum']}")
            print(f"  kolomnya tidak ada di arsip : {kosong}")
            print(f"Vonis usulan      : {counts['PASS']} PASS, "
                  f"{counts['NOT PASS']} NOT PASS")
            print(f"\n-> {path}")
            print("Vonis di draf ini USULAN — periksa dulu, pakai kolom Override "
                  "kalau keputusannya berbeda.")
            return None

        self._run("draf SSH", self.log_ssh, work, cancellable=True)

    # ------------------------------------------------------------ tab Data
    def _tab_data(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="Data")

        card = Card(page, "Masukkan data ke arsip")
        card.pack(fill="x", padx=8, pady=8)
        tk.Label(card.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
                 text=("Tarikan PMOWS dan workbook SSV masuk lewat daftar yang sama — "
                       "jenisnya dikenali otomatis.\nSSV dipakai sebagai cadangan: "
                       "PMOWS selalu menang, SSV hanya menambal tanggal yang belum ada, "
                       "dan hanya memberi grain 1d dan BH."),
                 ).pack(fill="x", pady=(0, 6))

        pick = tk.Frame(card.body, bg=BG_CARD)
        pick.pack(fill="x")
        Button(pick, "Pilih file…", self._pick_files).pack(side="left")
        Button(pick, "Ambil semua dari Inbox", self._pick_inbox).pack(side="left", padx=6)
        Button(pick, "Kosongkan", self._clear_files).pack(side="left")
        self.lbl_files = label(pick, "0 file", FG_DIM)
        self.lbl_files.pack(side="left", padx=12)

        self.files_box = tk.Listbox(card.body, height=7, bg=BG_LIST, fg=FG,
                                    font=FONT_MONO, relief="flat",
                                    selectbackground=ACCENT, selectforeground=ON_ACCENT,
                                    highlightthickness=1, highlightbackground=BORDER)
        self.files_box.pack(fill="x", pady=6)

        options = tk.Frame(card.body, bg=BG_CARD)
        options.pack(fill="x")
        label(options, "grain").pack(side="left")
        self.v_in_grain = tk.StringVar(value="otomatis")
        self.combo(options, self.v_in_grain, ["otomatis"] + GRAINS, 10).pack(
            side="left", padx=(4, 14))
        label(options, "source").pack(side="left")
        self.v_source = tk.StringVar(value="daily_auto")
        self.combo(options, self.v_source, ["daily_auto", "manual"], 12).pack(
            side="left", padx=(4, 14))
        self.v_dry = tk.BooleanVar(value=True)
        check(options, "dry-run (tidak menulis)", self.v_dry).pack(side="left")
        self.v_force = tk.BooleanVar(value=False)
        check(options, "force (proses ulang)", self.v_force).pack(side="left")
        self.v_prefer_ssv = tk.BooleanVar(value=False)
        check(options, "SSV menimpa PMOWS", self.v_prefer_ssv, WARN).pack(side="left")
        Button(options, "Jalankan", self._run_ingest, primary=True).pack(side="right")

        history = Card(page, "Riwayat ingest — untuk membatalkan unggahan yang salah")
        history.pack(fill="x", padx=8, pady=(0, 4))
        tk.Label(history.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT,
                 anchor="w",
                 text=("Membatalkan batch MENGHAPUS barisnya, bukan mengembalikan "
                       "keadaan sebelumnya. Kalau batch itu sempat menimpa tarikan "
                       "lain,\nyang tersisa adalah lubang — setelah dibatalkan, "
                       "unggah ulang berkas yang benar."),
                 ).pack(fill="x", pady=(0, 4))
        row = tk.Frame(history.body, bg=BG_CARD)
        row.pack(fill="x")
        Button(row, "Muat riwayat", self._load_batches).pack(side="left")
        Button(row, "Batalkan batch terpilih", self._undo_batch).pack(side="left", padx=6)
        self.batch_box = tk.Listbox(history.body, height=5, bg=BG_LIST, fg=FG,
                                    font=FONT_MONO, relief="flat",
                                    selectbackground=ACCENT, selectforeground=ON_ACCENT,
                                    highlightthickness=1, highlightbackground=BORDER)
        self.batch_box.pack(fill="x", pady=6)
        self._batches: list = []

        archive_card = Card(page, "Isi arsip")
        archive_card.pack(fill="both", expand=True, padx=8, pady=(0, 4))
        row = tk.Frame(archive_card.body, bg=BG_CARD)
        row.pack(fill="x", pady=(0, 4))
        Button(row, "Periksa cakupan", self._run_check).pack(side="left")
        Button(row, "Metrik tersedia", self._run_catalog).pack(side="left", padx=6)
        Button(row, "Ekspor tabel…", lambda: self._export("archive")).pack(side="left")
        self.tbl_archive = Table(archive_card.body, height=8)
        self.tbl_archive.pack(fill="both", expand=True)

        log_card = Card(page, "Log")
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_data = LogView(log_card.body, height=14)
        self.log_data.pack(fill="both", expand=True)

    # ------------------------------------------------------ tab Pengaturan
    def _tab_settings(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="Pengaturan")

        card = Card(page, "Folder dan file")
        card.pack(fill="x", padx=8, pady=8)
        self.p_archive = PathRow(card.body, "Arsip Parquet", "dir")
        self.p_catalog = PathRow(card.body, "Katalog (.parquet)", "file")
        self.p_inbox = PathRow(card.body, "Inbox / Drive", "dir")
        self.p_siteref = PathRow(card.body, "Siteref (opsional)", "file")
        self.p_output = PathRow(card.body, "Output", "dir")
        for row in (self.p_archive, self.p_catalog, self.p_inbox,
                    self.p_siteref, self.p_output):
            row.pack(fill="x", pady=2)
        tk.Label(card.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
                 text=("Siteref bersifat opsional dan hanya menambahkan Site ID serta "
                       "Cluster. Kalau filenya tidak terbaca, ingest tetap jalan dan "
                       "kedua kolom itu dibiarkan kosong."),
                 ).pack(fill="x", pady=(6, 0))

        actions = tk.Frame(card.body, bg=BG_CARD)
        actions.pack(fill="x", pady=(8, 2))
        Button(actions, "Simpan", self._save, primary=True).pack(side="left")
        Button(actions, "Periksa modul", self._check_modules).pack(side="left", padx=6)
        Button(actions, "Segarkan isi arsip", self._refresh_inventory).pack(side="left")

        build = Card(page, "Bangun katalog indikator dari zip mapping PMOWS")
        build.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.p_zips = PathRow(build.body, "Folder zip", "dir")
        self.p_zips.pack(fill="x", pady=2)
        Button(build.body, "Bangun katalog", self._build_catalog).pack(anchor="w", pady=6)
        self.log_settings = LogView(build.body, height=12)
        self.log_settings.pack(fill="both", expand=True)

    # ------------------------------------------------------------- settings
    def _restore(self) -> None:
        for key, widget in (("archive", self.p_archive), ("catalog", self.p_catalog),
                            ("inbox", self.p_inbox), ("siteref", self.p_siteref),
                            ("output", self.p_output), ("zips", self.p_zips),
                            ("ssh_sample", self.p_ssh_sample),
                            ("ssh_mapping", self.p_ssh_mapping)):
            widget.set(self.settings.get(key, ""))
        if not self.p_archive.get():
            self.p_archive.set(str(APP_DIR / "archive"))
        if not self.p_catalog.get():
            candidate = APP_DIR / "indicator_catalog.parquet"
            if candidate.exists():
                self.p_catalog.set(str(candidate))
        if not self.p_output.get():
            self.p_output.set(str(APP_DIR / "output"))
        if not self.p_ssh_mapping.get():
            candidate = APP_DIR / "kpi_mapping_4g.csv"
            if candidate.exists():
                self.p_ssh_mapping.set(str(candidate))

    def _save(self) -> None:
        self.settings.update({
            "archive": self.p_archive.get(), "catalog": self.p_catalog.get(),
            "inbox": self.p_inbox.get(), "siteref": self.p_siteref.get(),
            "output": self.p_output.get(), "zips": self.p_zips.get(),
            "ssh_sample": self.p_ssh_sample.get(),
            "ssh_mapping": self.p_ssh_mapping.get(),
        })
        save_settings(self.settings)
        self._set_status("pengaturan disimpan", OK)
        self._refresh_inventory()

    def _on_close(self) -> None:
        if self.busy and not messagebox.askyesno(
                "Masih ada proses berjalan",
                "Sebuah proses belum selesai. Menutup sekarang bisa "
                "meninggalkan berkas yang tertulis separuh.\n\nTetap tutup?"):
            return
        self._save()
        self.destroy()

    def _set_status(self, text: str, colour: str = FG_DIM) -> None:
        self.status.configure(text=text, fg=colour)

    def _set_running(self, running: bool, cancellable: bool = False) -> None:
        """Kunci tombol primer dan jalankan bar selama proses berlangsung."""
        for button in Button.registry:
            try:
                button.configure(state="disabled" if running else "normal")
            except tk.TclError:
                pass
        if running:
            self.progress.pack(side="right", padx=(0, 10))
            self.progress.start(12)
            if cancellable:
                self.btn_cancel.configure(text="Batalkan", state="normal", fg=ERR)
                self.btn_cancel.pack(side="right", padx=(0, 8))
        else:
            self.progress.stop()
            self.progress.pack_forget()
            self.btn_cancel.pack_forget()

    def _request_cancel(self) -> None:
        """
        Minta pekerjaan berhenti. Berhentinya terjadi di sela berkas
        berikutnya — berkas yang sedang dibaca tetap diselesaikan, karena
        menyela pandas di tengah pembacaan akan meninggalkan keadaan yang
        tidak menentu.
        """
        self.cancel.set()
        self.btn_cancel.configure(text="Menghentikan…", state="disabled",
                                  fg=T.FG_MUTED)
        self._set_status("menunggu berkas berjalan selesai…", WARN)

    # ------------------------------------------------- inventaris arsip
    def _refresh_inventory(self) -> None:
        """
        Baca apa yang benar-benar ADA di arsip, lalu pakai untuk mengisi
        dropdown di tab KPI.

        Tanpa ini pengguna bisa memilih kombinasi yang memang tidak ada
        isinya — misalnya grain 1H padahal arsip cuma berisi SSV yang
        memberi 1d dan BH — lalu melihat hasil kosong tanpa tahu sebabnya.
        """
        archive = self.p_archive.get()
        if not archive:
            return

        def work():
            from core.archive import query as pq
            if pq.archive_is_empty(Path(archive)):
                return None
            with self._connect(archive) as connection:
                return connection.execute("""
                    SELECT tech, grain, MIN(date) AS lo, MAX(date) AS hi,
                           COUNT(DISTINCT date) AS days
                    FROM obs GROUP BY tech, grain ORDER BY tech, grain
                """).df()

        def done(frame):
            self.inventory = frame
            if frame is None or frame.empty:
                self.lbl_inventory.configure(text="arsip: kosong", fg=WARN)
                self._apply_scope_hint()
                return
            parts = [f"{row.tech}/{row.grain} {row.days}h" for row in frame.itertuples()]
            self.lbl_inventory.configure(text="arsip: " + "  ".join(parts), fg=FG_DIM)
            techs = sorted(frame["tech"].unique())
            self.cb_tech["values"] = techs
            if self.v_tech.get() not in techs:
                self.v_tech.set(techs[0])
            self._on_scope_change()

        self._run_quiet(work, done)

    @staticmethod
    def _as_date(value) -> str:
        """Rentang tanggal ditulis YYYY-MM-DD; bagian jam dari DuckDB dibuang
        supaya bisa dipakai apa adanya sebagai filter."""
        return str(value)[:10]

    def _scope_row(self, tech: str, grain: str):
        if self.inventory is None or self.inventory.empty:
            return None
        match = self.inventory[(self.inventory["tech"] == tech)
                               & (self.inventory["grain"] == grain)]
        return None if match.empty else match.iloc[0]

    def _grains_for(self, tech: str) -> list[str]:
        if self.inventory is None or self.inventory.empty:
            return []
        return sorted(self.inventory[self.inventory["tech"] == tech]["grain"].unique())

    def _forced_grain(self) -> str:
        """Tampilan per jam dan profil 24 jam hanya masuk akal dari data hourly."""
        return VIEWS[self.v_view.get()][0]

    def _on_view_change(self) -> None:
        forced = self._forced_grain()
        if forced:
            self.v_grain.set(forced)
            self.cb_grain.configure(state="disabled")
            self.lbl_grain.configure(text="sumber (1H)", fg=FG_DIM)
        else:
            self.cb_grain.configure(state="readonly")
            self.lbl_grain.configure(text="sumber", fg=FG)
        self._on_scope_change()

    def _apply_scope_hint(self) -> None:
        if self.inventory is None or self.inventory.empty:
            self.lbl_scope.configure(text="arsip kosong — isi lewat tab Data dulu",
                                     fg=WARN)
            return
        tech = self.v_tech.get()
        grains = self._grains_for(tech)
        if not self._forced_grain():
            self.cb_grain["values"] = grains or GRAINS
            if grains and self.v_grain.get() not in grains:
                self.v_grain.set(grains[0])
        row = self._scope_row(tech, self.v_grain.get())
        if row is None:
            if self._forced_grain():
                self.lbl_scope.configure(
                    text=f"belum ada data hourly untuk {tech} — tampilan ini butuh "
                         f"grain 1H (tersedia: {', '.join(grains) or 'tidak ada'})",
                    fg=WARN)
            else:
                self.lbl_scope.configure(
                    text=f"kosong untuk {tech}. Tersedia: "
                         f"{', '.join(grains) or 'tidak ada'}", fg=WARN)
        else:
            self.lbl_scope.configure(
                text=f"{self._as_date(row.lo)} … {self._as_date(row.hi)}  "
                     f"({row.days} hari)", fg=OK)

    def _on_scope_change(self) -> None:
        self._apply_scope_hint()
        row = self._scope_row(self.v_tech.get(), self.v_grain.get())
        if row is not None:
            lo, hi = self._as_date(row.lo), self._as_date(row.hi)
            # Batas kalender mengikuti isi arsip, jadi rentang yang pasti
            # kosong tidak bisa dipilih sama sekali.
            self.de_start.set_bounds(lo, hi)
            self.de_end.set_bounds(lo, hi)
            for widget in (self.de_ssh_b1, self.de_ssh_b2,
                           self.de_ssh_a1, self.de_ssh_a2):
                widget.set_bounds(lo, hi)
            self.v_start.set(lo)
            self.v_end.set(hi)
        else:
            self.de_start.set_bounds(None, None)
            self.de_end.set_bounds(None, None)
        self._load_metrics()

    def _on_tab(self, _event=None) -> None:
        try:
            title = self.notebook.tab(self.notebook.select(), "text")
        except tk.TclError:
            return
        self.lbl_files.configure(text=f"{self.files_box.size()} file")
        if title == "KPI" and not self.cb_metric["values"]:
            self._refresh_inventory()

    # --------------------------------------------------- eksekusi berlatar
    @staticmethod
    @contextmanager
    def _connect(archive: str):
        """
        archive HARUS sudah dibaca di main thread — widget Tk tidak boleh
        disentuh dari thread pekerja.

        Koneksi ditutup lewat context manager; membiarkannya di-GC dari thread
        pekerja membuat proses crash saat beberapa query berurutan.
        """
        from core.archive import query as pq
        connection = pq.connect(Path(archive))
        try:
            yield connection
        finally:
            connection.close()

    def _run(self, name: str, log: LogView, work,
             cancellable: bool = False) -> None:
        if self.busy:
            messagebox.showinfo("Sedang berjalan", "Tunggu proses sebelumnya selesai.")
            return
        self.busy = True
        self.cancel.clear()
        self._set_status(f"{name}…", ACCENT)
        # Tombol Batalkan hanya ditampilkan untuk pekerjaan yang benar-benar
        # memeriksa flag-nya. Tombol yang muncul lalu tidak berpengaruh lebih
        # buruk daripada tidak ada tombol sama sekali — pengguna menekannya,
        # melihat "Menghentikan…", dan tidak ada yang berhenti.
        self._set_running(True, cancellable=cancellable)
        log.clear()

        def target():
            stream = _QueueStream(self.queue, log)
            try:
                with redirect_stdout(stream), redirect_stderr(stream):
                    result = work()
                self.queue.put(("done", name, result))
            except Exception:
                stream.write(traceback.format_exc())
                self.queue.put(("fail", name, None))

        threading.Thread(target=target, daemon=True).start()

    def _run_quiet(self, work, done) -> None:
        def target():
            try:
                self.queue.put(("quiet", done, work()))
            except Exception:
                self.queue.put(("quiet", done, None))

        threading.Thread(target=target, daemon=True).start()

    def _drain(self) -> None:
        while True:
            try:
                item = self.queue.get_nowait()
            except queue.Empty:
                break
            kind = item[0]
            if kind == "log":
                item[1].write(item[2])
            elif kind == "quiet":
                try:
                    item[1](item[2])
                except Exception:
                    pass
            elif kind == "done":
                self.busy = False
                self._set_running(False)
                if self.cancel.is_set():
                    self._set_status(f"{item[1]}: DIBATALKAN", WARN)
                else:
                    self._set_status(f"{item[1]}: selesai", OK)
                if callable(item[2]):
                    item[2]()
            elif kind == "fail":
                self.busy = False
                self._set_running(False)
                self._set_status(f"{item[1]}: GAGAL — lihat panel log", ERR)
        self.after(80, self._drain)

    # ------------------------------------------------------------ tindakan
    def _check_modules(self) -> None:
        self.log_settings.clear()
        for module in ("pandas", "duckdb", "pyarrow", "openpyxl", "pyxlsb"):
            try:
                __import__(module)
                self.log_settings.write(f"  [ok]   {module}\n")
            except ImportError:
                note = " (hanya perlu untuk membaca SSV .xlsb)" if module == "pyxlsb" else ""
                self.log_settings.write(f"  [-]    {module} TIDAK ADA{note}\n")
        for name in ("pmows_ingest.py", "pmows_query.py", "ssv_reader.py",
                     "build_indicator_catalog.py"):
            mark = "ok" if (APP_DIR / name).exists() else "-"
            self.log_settings.write(f"  [{mark}]   {name}\n")

    def _build_catalog(self) -> None:
        folder = self.p_zips.get()
        if not folder:
            messagebox.showwarning("Folder kosong", "Pilih folder berisi zip mapping PMOWS.")
            return
        out = Path(self.p_catalog.get() or APP_DIR / "indicator_catalog.parquet").parent

        def work():
            from core import catalog as builder
            catalog = builder.build(Path(folder))
            out.mkdir(parents=True, exist_ok=True)
            catalog.to_parquet(out / "indicator_catalog.parquet", index=False)
            catalog.to_csv(out / "indicator_catalog.csv", index=False)
            print(f"Katalog: {len(catalog)} baris -> {out}")
            print(catalog.groupby(["tech", "model_type"]).size().to_string())
            return lambda: self.p_catalog.set(str(out / "indicator_catalog.parquet"))

        self._run("bangun katalog", self.log_settings, work)

    def _pick_files(self) -> None:
        chosen = filedialog.askopenfilenames(
            initialdir=self.p_inbox.get() or str(APP_DIR),
            filetypes=[("Data", "*.csv *.xlsx *.xlsm *.xlsb"), ("Semua", "*.*")])
        for path in chosen:
            self.files_box.insert("end", path)
        self.lbl_files.configure(text=f"{self.files_box.size()} file")

    def _pick_inbox(self) -> None:
        folder = self.p_inbox.get()
        if not folder:
            messagebox.showwarning("Inbox kosong", "Atur folder Inbox di tab Pengaturan.")
            return
        found = sorted(p for p in Path(folder).rglob("*")
                       if p.suffix.lower() in {".csv", ".xlsx", ".xlsm", ".xlsb"}
                       and not p.name.startswith("~$"))
        self.files_box.delete(0, "end")
        for path in found:
            self.files_box.insert("end", str(path))
        self.lbl_files.configure(text=f"{len(found)} file")
        self._set_status(f"{len(found)} file dari inbox")

    def _clear_files(self) -> None:
        self.files_box.delete(0, "end")
        self.lbl_files.configure(text="0 file")

    def _run_ingest(self) -> None:
        files = list(self.files_box.get(0, "end"))
        if not files:
            messagebox.showwarning("Tidak ada file", "Pilih file dulu.")
            return
        catalog_path = self.p_catalog.get()
        if not catalog_path or not Path(catalog_path).exists():
            messagebox.showwarning("Katalog tidak ada",
                                   "Bangun atau pilih indicator_catalog.parquet dulu.")
            return
        # Periksa ukuran SEBELUM apa pun dimulai. Salah pilih berkas
        # berukuran giga adalah kesalahan yang paling murah dicegah di sini,
        # dan paling mahal kalau baru ketahuan setelah proses berjalan.
        besar = []
        total_mb = 0.0
        for name in files:
            try:
                size = Path(name).stat().st_size / 1_048_576
            except OSError:
                continue
            total_mb += size
            if size > 200:
                besar.append(f"{Path(name).name} — {size:,.0f} MB")
        if besar:
            rincian = "\n".join(besar[:6])
            if len(besar) > 6:
                rincian += f"\n… dan {len(besar) - 6} lagi"
            if not messagebox.askyesno(
                "Berkas berukuran besar",
                f"{len(besar)} berkas berukuran di atas 200 MB "
                f"(total semua berkas {total_mb:,.0f} MB):\n\n{rincian}\n\n"
                f"Memprosesnya bisa memakan waktu lama. Lanjutkan?"):
                return

        archive = Path(self.p_archive.get())
        siteref = Path(self.p_siteref.get()) if self.p_siteref.get() else None
        grain = None if self.v_in_grain.get() == "otomatis" else self.v_in_grain.get()
        source, dry, force = self.v_source.get(), self.v_dry.get(), self.v_force.get()
        prefer = self.v_prefer_ssv.get()
        cancel = self.cancel

        def work():
            import pandas as pd
            from core.archive import ingest as ingest
            from core.archive import ssv_reader as reader
            archive.mkdir(parents=True, exist_ok=True)
            catalog = pd.read_parquet(catalog_path)
            ok = ssv_rows = 0
            dibatalkan = 0
            for index, name in enumerate(files):
                if cancel.is_set():
                    dibatalkan = len(files) - index
                    print(f"\n[DIBATALKAN] {dibatalkan} berkas tidak diproses.")
                    break
                path = Path(name)
                try:
                    if looks_like_ssv(path):
                        print(f"\n=== {path.name}  [SSV]")
                        batch = f"ssv-{pd.Timestamp.now(tz='UTC'):%Y%m%dT%H%M%S}"
                        rows = 0
                        for sheet, (tech, sheet_grain, width) in reader.SHEETS.items():
                            if cancel.is_set():
                                print("  [DIBATALKAN] sisa sheet tidak dibaca")
                                break
                            rows += reader.process_sheet(
                                path, sheet, tech, sheet_grain, width, catalog,
                                archive, siteref, batch, prefer, dry)
                        ssv_rows += rows
                        ok += 1
                    else:
                        ok += bool(ingest.ingest_one(path, catalog, archive, siteref,
                                                     source, dry, force, grain))
                except Exception:
                    print(f"  [GAGAL] {path.name}")
                    print(traceback.format_exc())
            print(f"\n{ok}/{len(files)} file diproses"
                  + (f", {dibatalkan} dilewati karena dibatalkan." if dibatalkan
                     else "."))
            if dibatalkan and not dry:
                print("Berkas yang sudah terlanjur masuk TETAP ada di arsip. "
                      "Kalau ingin dibuang, pakai panel Riwayat ingest di bawah.")
            if ssv_rows:
                print(f"{ssv_rows:,} baris dari SSV (grain 1d dan BH; SSV tidak "
                      f"pernah memberi 1H).")
            if dry:
                print("Ini dry-run — tidak ada yang ditulis ke arsip.")
            return None if dry else self._refresh_inventory

        self._run("ingest", self.log_data, work, cancellable=True)

    # ------------------------------------------------------------- riwayat
    def _load_batches(self) -> None:
        archive = Path(self.p_archive.get())

        def work():
            from core.archive import ingest as ingest
            batches = ingest.list_batches(archive)
            print(f"{len(batches)} batch terakhir di ledger.")
            return lambda: self._fill_batches(batches)

        self._run("muat riwayat", self.log_data, work)

    def _fill_batches(self, batches: list) -> None:
        self._batches = batches
        self.batch_box.delete(0, "end")
        for record in batches:
            dates = record.get("dates") or []
            span = f"{dates[0]}..{dates[-1]}" if dates else "-"
            self.batch_box.insert(
                "end",
                f"{record['batch_id']}  {str(record.get('file'))[:38]:40s} "
                f"{record.get('rows', 0):>9,} baris  {span}")

    def _undo_batch(self) -> None:
        selection = self.batch_box.curselection()
        if not selection or not self._batches:
            messagebox.showwarning("Belum dipilih",
                                   "Muat riwayat lalu pilih satu batch.")
            return
        record = self._batches[selection[0]]
        if not messagebox.askyesno(
            "Batalkan batch?",
            f"Buang seluruh baris dari batch ini?\n\n"
            f"{record.get('file')}\n{record['batch_id']}\n"
            f"{record.get('rows', 0):,} baris\n\n"
            f"Ini MENGHAPUS, bukan mengembalikan keadaan sebelumnya. Kalau batch "
            f"ini sempat menimpa tarikan lain, data lama tidak kembali."):
            return
        archive = Path(self.p_archive.get())
        batch_id = record["batch_id"]

        def work():
            from core.archive import ingest as ingest
            result = ingest.undo_batch(archive, batch_id)
            print(f"Batch {batch_id} dibatalkan.")
            print(f"  {result['rows_removed']:,} baris dibuang dari "
                  f"{len(result['partitions'])} partisi")
            if result["emptied"]:
                print(f"  {len(result['emptied'])} partisi jadi kosong dan dihapus")
            print("Kalau data itu seharusnya ada, unggah ulang berkas yang benar.")
            return self._refresh_inventory

        self._run("batalkan batch", self.log_data, work)

    # ---------------------------------------------------------------- arsip
    def _run_check(self) -> None:
        archive = self.p_archive.get()

        def work():
            with self._connect(archive) as connection:
                coverage = connection.execute("""
                    SELECT tech, grain, date,
                           COUNT(DISTINCT entity)         AS cells,
                           COUNT(DISTINCT hour)           AS hours,
                           COUNT(DISTINCT indicator_code) AS indicators,
                           COUNT(value)                   AS values_present,
                           CASE WHEN ANY_VALUE(grain) <> '1H' THEN ''
                                WHEN BOOL_AND(CAST(day_complete AS BOOLEAN)) THEN ''
                                ELSE 'PARSIAL' END        AS status,
                           STRING_AGG(DISTINCT source, '+') AS source
                    FROM obs GROUP BY tech, grain, date ORDER BY tech, grain, date
                """).df()
                if coverage.empty:
                    print("Arsip masih kosong — belum ada file Parquet.")
                    print("Masukkan file lewat panel di atas, dan hilangkan centang "
                          "dry-run supaya datanya benar-benar ditulis.")
                    self.results["archive"] = coverage
                    return lambda: self.tbl_archive.show(coverage)

                gaps = connection.execute("""
                    WITH bounds AS (SELECT tech, grain, MIN(date) lo, MAX(date) hi
                                    FROM obs GROUP BY tech, grain),
                    calendar AS (SELECT b.tech, b.grain,
                                        UNNEST(generate_series(b.lo, b.hi,
                                                               INTERVAL 1 DAY))::DATE AS date
                                 FROM bounds b)
                    SELECT c.tech, c.grain, c.date FROM calendar c
                    LEFT JOIN (SELECT DISTINCT tech, grain, date FROM obs) o
                           ON o.tech = c.tech AND o.grain = c.grain AND o.date = c.date
                    WHERE o.date IS NULL ORDER BY 1, 2, 3
                """).df()
                print(f"{len(coverage)} partisi di arsip.\n")
                print("Lubang tanggal:")
                print("  (tidak ada)" if gaps.empty else gaps.to_string(index=False))
                ledger = Path(archive) / "_ledger.jsonl"
                if ledger.exists():
                    records = [json.loads(line) for line in
                               ledger.read_text(encoding="utf-8").splitlines()]
                    rejected = [r for r in records if r.get("status") == "rejected"]
                    print(f"\nLedger: {len(records)} entri, {len(rejected)} ditolak")
                    for record in rejected[-8:]:
                        print(f"  ! {record.get('file')}: {record.get('reason')}")
                self.results["archive"] = coverage
                return lambda: self.tbl_archive.show(coverage)

        self._run("periksa arsip", self.log_data, work)

    def _run_catalog(self) -> None:
        archive = self.p_archive.get()

        def work():
            with self._connect(archive) as connection:
                frame = connection.execute("""
                    SELECT tech, grain, base_metric,
                           STRING_AGG(DISTINCT role, '+' ORDER BY role) AS roles,
                           CASE WHEN BOOL_OR(role = 'NUM') AND BOOL_OR(role = 'DEN')
                                THEN 'rasio' ELSE 'skalar' END AS jenis,
                           COUNT(value) AS values_present
                    FROM obs GROUP BY tech, grain, base_metric
                    HAVING COUNT(value) > 0 ORDER BY tech, grain, base_metric
                """).df()
            print("Arsip masih kosong — belum ada metrik." if frame.empty
                  else f"{len(frame)} metrik tersedia di arsip.")
            self.results["archive"] = frame
            return lambda: self.tbl_archive.show(frame)

        self._run("daftar metrik", self.log_data, work)

    # ------------------------------------------------------------------ KPI
    def _load_metrics(self) -> None:
        archive, tech, grain = self.p_archive.get(), self.v_tech.get(), self.v_grain.get()

        def work():
            from core.archive import query as pq
            if not archive or pq.archive_is_empty(Path(archive)):
                return {}
            with self._connect(archive) as connection:
                metrics = connection.execute("""
                    SELECT DISTINCT base_metric FROM obs
                    WHERE tech = ? AND grain = ? AND value IS NOT NULL
                    ORDER BY base_metric
                """, [tech, grain]).df()["base_metric"].tolist()
                clusters = connection.execute("""
                    SELECT DISTINCT cluster AS c FROM obs
                    WHERE tech = ? AND grain = ? AND cluster IS NOT NULL
                    ORDER BY c
                """, [tech, grain]).df()["c"].tolist()
                sites = connection.execute("""
                    SELECT DISTINCT CAST(site_id AS VARCHAR) AS s FROM obs
                    WHERE tech = ? AND grain = ? AND site_id IS NOT NULL
                    ORDER BY s
                """, [tech, grain]).df()["s"].tolist()
                bands = connection.execute("""
                    SELECT DISTINCT CAST(band AS VARCHAR) AS b FROM obs
                    WHERE tech = ? AND grain = ? AND band IS NOT NULL
                    ORDER BY b
                """, [tech, grain]).df()["b"].tolist()
            return {"metrics": metrics, "sites": sites, "bands": bands,
                    "clusters": clusters}

        def done(data):
            data = data or {}
            names = data.get("metrics") or []
            self.cb_metric["values"] = names
            if names and self.v_metric.get() not in names:
                self.v_metric.set(names[0])
            elif not names:
                self.v_metric.set("")

            self.cb_cluster["values"] = [""] + (data.get("clusters") or [])
            self._all_sites = data.get("sites") or []
            self.cb_site["values"] = [""] + self._all_sites
            self.cb_band["values"] = [""] + (data.get("bands") or [])
            if self.v_site.get() and self.v_site.get() not in self._all_sites:
                self.v_site.set("")
            self.lbl_site_count.configure(
                text=f"{len(self._all_sites)} site" if self._all_sites
                else "site_id kosong — siteref belum terpasang dan kolom MSC juga kosong")

        self._run_quiet(work, done)

    def _filter_site_list(self, event=None) -> None:
        """
        Ketik sebagian nama site untuk mempersempit daftar dropdown — persis
        kotak pencarian di filter Excel. Tombol navigasi dibiarkan lewat
        supaya daftar tetap bisa ditelusuri dengan panah.
        """
        if event is not None and event.keysym in {
            "Up", "Down", "Left", "Right", "Return", "Tab", "Escape"
        }:
            return
        typed = self.v_site.get().strip().lower()
        pool = getattr(self, "_all_sites", [])
        matches = [s for s in pool if typed in s.lower()] if typed else pool
        self.cb_site["values"] = [""] + matches
        self.lbl_site_count.configure(
            text=f"{len(matches)} dari {len(pool)} site" if typed
            else f"{len(pool)} site")

    class _Args:
        pass

    def _run_query(self) -> None:
        if not self.v_metric.get():
            messagebox.showwarning(
                "Metrik kosong",
                "Pilih metrik dulu. Kalau daftarnya kosong, arsip belum punya data "
                "untuk kombinasi ini — lihat keterangan di sebelah kanan dropdown.")
            return
        archive = self.p_archive.get()
        view = self.v_view.get()
        bucket = VIEWS[view][1]
        tech, grain = self.v_tech.get(), self.v_grain.get()
        available = self._grains_for(tech)
        args = App._Args()
        args.tech, args.grain = tech, grain
        args.metric = self.v_metric.get()
        args.start = self.v_start.get() or None
        args.end = self.v_end.get() or None
        args.site = self.v_site.get() or None
        args.band = self.v_band.get() or None
        args.cluster = self.v_cluster.get() or None
        group_by = self.v_by.get().split() if self.v_by.get() else []
        args.by = group_by
        args.agg = self.v_agg.get()

        def work():
            from core.archive import query as pq
            with self._connect(archive) as connection:
                frame = pq.run_metric(connection, args, bucket).df()
            if frame.empty:
                print(f"Tidak ada data: {tech} / {grain} / '{args.metric}' "
                      f"pada {args.start} … {args.end}.")
                if available and grain not in available:
                    print(f"Grain yang ADA untuk {tech}: {', '.join(available)}.")
                elif bucket in {"time", "hour"}:
                    print("Tampilan ini dihitung dari data hourly (grain 1H). "
                          "Arsip yang hanya berisi SSV tidak punya 1H.")
                else:
                    print("Periksa rentang tanggal dan filter site/band.")
            else:
                pq.warn_if_ratio_like(args, frame)
                for column in args.by:
                    if column in frame.columns and frame[column].notna().sum() == 0:
                        print(f"Kolom '{column}' kosong untuk seluruh baris — "
                              f"semua seri digabung jadi '(tanpa {column})'.")
                        if column == "site_id":
                            print("Site ID hanya terisi kalau siteref dipasang saat "
                                  "ingest. Setel siteref di tab Pengaturan, lalu "
                                  "ingest ulang dengan centang force.")
                note = {"date": "per tanggal", "time": "per jam",
                        "hour": "profil 24 jam"}[bucket]
                print(f"{len(frame)} baris ({note}). Rasio = SUM(num)/SUM(den); "
                      f"skalar diagregasi dengan {args.agg}.")
                if bucket == "hour":
                    peak = frame.loc[frame["value"].idxmax()]
                    print(f"Puncak: jam {int(peak['bucket']):02d}:00  "
                          f"nilai={peak['value']:,.2f}")
            self.results["kpi"] = frame
            return lambda: self._show_result(frame, args.metric, bucket, group_by)

        self._run("query", self.log_kpi, work)

    def _redraw_chart(self) -> None:
        """Ganti batas jumlah seri tanpa menjalankan query ulang."""
        last = getattr(self, "_last_plot", None)
        if last:
            self._show_result(*last, table=False)

    def _max_series(self) -> int | None:
        value = self.v_max_series.get()
        return None if value == "semua" else int(value)

    def _show_result(self, frame, metric: str, bucket: str, group_by: list[str],
                     table: bool = True) -> None:
        self._last_plot = (frame, metric, bucket, group_by)
        if table:
            self.tbl_kpi.show(frame)
        if frame is None or len(frame) == 0:
            self.chart_kpi.clear("Query tidak menghasilkan baris — lihat catatan di bawah.")
            return
        from core.reports import excel_report as excel_report
        pivoted = excel_report.pivot_result(frame, group_by)
        stacked = excel_report._is_stacked(metric, max(len(pivoted.columns) - 1, 0))
        partial = set()
        if "status" in frame.columns:
            partial = set(frame.loc[frame["status"].astype(str).str.strip() != "",
                                    "bucket"].tolist())
        title = metric + (f"  ·  per {' + '.join(group_by)}" if group_by else "")
        self.chart_kpi.show(pivoted, bucket, title, stacked, partial,
                            max_series=self._max_series())

    # -------------------------------------------------------------- laporan
    def _report_metrics(self) -> list[str]:
        return list(self.report_box.get(0, "end"))

    def _report_add(self) -> None:
        metric = self.v_metric.get()
        if not metric:
            return
        if metric in self._report_metrics():
            self._set_status(f"'{metric}' sudah ada di daftar laporan", WARN)
            return
        self.report_box.insert("end", metric)
        self._set_status(f"{self.report_box.size()} metrik di daftar laporan")

    def _report_remove(self) -> None:
        for index in reversed(self.report_box.curselection()):
            self.report_box.delete(index)

    def _report_clear(self) -> None:
        self.report_box.delete(0, "end")

    def _build_report(self) -> None:
        """
        Satu workbook, satu chart per metrik. Kalau daftar laporan kosong,
        pakai metrik yang sedang dipilih — supaya tombol ini tetap berguna
        tanpa harus menyusun daftar dulu.
        """
        metrics = self._report_metrics() or ([self.v_metric.get()]
                                             if self.v_metric.get() else [])
        if not metrics:
            messagebox.showwarning("Tidak ada metrik",
                                   "Pilih metrik dulu, atau tambahkan beberapa ke "
                                   "daftar laporan.")
            return
        out_dir = Path(self.p_output.get() or APP_DIR / "output")
        out_dir.mkdir(parents=True, exist_ok=True)
        default = f"KPI_{self.v_tech.get()}_{self.v_start.get()}_{self.v_end.get()}.xlsx"
        target = filedialog.asksaveasfilename(
            initialdir=str(out_dir), initialfile=default, defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not target:
            return

        archive = self.p_archive.get()
        view = self.v_view.get()
        bucket = VIEWS[view][1]
        tech, grain = self.v_tech.get(), self.v_grain.get()
        group_by = self.v_by.get().split() if self.v_by.get() else []
        meta = {
            "title": f"KPI {tech} — {view}",
            "tech": tech, "grain": grain, "view": view,
            "start": self.v_start.get(), "end": self.v_end.get(),
            "site": self.v_site.get() or None, "band": self.v_band.get() or None,
            "cluster": self.v_cluster.get() or None,
            "by": group_by, "agg": self.v_agg.get(), "bucket": bucket,
        }
        cancel = self.cancel
        base = App._Args()
        base.tech, base.grain = tech, grain
        base.start = self.v_start.get() or None
        base.end = self.v_end.get() or None
        base.site = self.v_site.get() or None
        base.band = self.v_band.get() or None
        base.cluster = self.v_cluster.get() or None
        base.by = group_by
        base.agg = self.v_agg.get()

        def work():
            from core.archive import query as pq
            from core.reports import excel_report as excel_report
            results = {}
            with self._connect(archive) as connection:
                for index, metric in enumerate(metrics):
                    if cancel.is_set():
                        print(f"\n[DIBATALKAN] {len(metrics) - index} metrik "
                              f"tidak diproses.")
                        break
                    args = App._Args()
                    args.__dict__.update(base.__dict__)
                    args.metric = metric
                    frame = pq.run_metric(connection, args, bucket).df()
                    results[metric] = frame
                    print(f"  {metric}: {len(frame)} baris")
                    if frame.empty:
                        print(f"    [catatan] kosong — tidak akan ada chart-nya")
            path = excel_report.build_report(results, Path(target), meta)
            print(f"\n-> {path}")
            print("Sheet Ringkasan memuat cakupan, aturan agregasi, dan jumlah hari "
                  "PARSIAL per metrik.")
            return None

        self._run("buat laporan", self.log_kpi, work, cancellable=True)

    def _build_flash(self) -> None:
        """
        Laporan kilat: seluruh KPI yang ada di arsip, dibandingkan dengan
        periode sepanjang itu tepat sebelumnya.

        Rentangnya memakai kotak `dari` dan `sampai` yang sudah ada di layar
        ini — tidak ada kotak tanggal baru. Panjang periode dihitung dari
        selisih keduanya, lalu pembandingnya diambil persis sepanjang itu di
        belakangnya.
        """
        from datetime import date as _date

        archive = Path(self.p_archive.get())
        from core.archive import query as pq
        if pq.archive_is_empty(archive):
            messagebox.showwarning(
                "Arsip kosong",
                "Belum ada data di arsip. Masukkan tarikan lewat tab Data dulu.")
            return

        awal, akhir = self.v_start.get(), self.v_end.get()
        if not awal or not akhir:
            messagebox.showwarning("Rentang belum diisi",
                                   "Isi kotak dari dan sampai dulu.")
            return
        try:
            hari = (_date.fromisoformat(akhir) - _date.fromisoformat(awal)).days + 1
        except ValueError:
            messagebox.showwarning("Tanggal tidak terbaca",
                                   "Format tanggal harus YYYY-MM-DD.")
            return
        if hari < 1:
            messagebox.showwarning("Rentang terbalik",
                                   "Tanggal 'dari' melewati tanggal 'sampai'.")
            return

        scope = self._scope_row(self.v_tech.get(), self.v_grain.get())
        if scope is not None:
            tersedia = (_date.fromisoformat(akhir)
                        - _date.fromisoformat(self._as_date(scope.lo))).days + 1
            if tersedia < hari * 2:
                # Pembanding butuh rentang sepanjang periode ini di belakangnya.
                # Kalau arsip belum sepanjang itu, kolom "periode sebelumnya"
                # akan kosong — lebih baik dikatakan sekarang.
                if not messagebox.askyesno(
                    "Pembanding tidak lengkap",
                    f"Periode {hari} hari butuh {hari} hari lagi sebelumnya "
                    f"sebagai pembanding, tapi arsip hanya punya {tersedia} hari "
                    f"sampai {akhir}.\n\nKolom perbandingan akan kosong "
                    f"sebagian. Tetap lanjutkan?"):
                    return

        out_dir = Path(self.p_output.get() or APP_DIR / "output")
        out_dir.mkdir(parents=True, exist_ok=True)
        default = f"Flash_Report_{self.v_tech.get()}_{akhir}.xlsx"
        target = filedialog.asksaveasfilename(
            initialdir=str(out_dir), initialfile=default, defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not target:
            return
        if Path(target).exists() and not messagebox.askyesno(
                "Timpa berkas?", f"{Path(target).name} sudah ada. Timpa?"):
            return

        tech, grain = self.v_tech.get(), self.v_grain.get()
        semua = self.v_flash_semua.get()
        judul = f"Flash Report KPI — {tech}"

        def work():
            from core.reports import flash_report as flash_report
            path, kpis, cek, sorotan, kini, lalu = flash_report.build(
                archive, tech, grain, akhir, hari, Path(target), judul,
                semua=semua)
            memburuk = sum(1 for item in sorotan if item["arah"] == "memburuk")
            tanpa_arah = sum(1 for item in kpis if not item[3])
            print(f"Periode        : {kini[0]} … {kini[1]} ({hari} hari)")
            print(f"Pembanding     : {lalu[0]} … {lalu[1]}")
            print(f"KPI            : {len(kpis)}"
                  + (f" ({tanpa_arah} arahnya belum ditentukan)"
                     if tanpa_arah else ""))
            print(f"Cell           : {len(cek['cells'])}")
            print(f"Sorotan (>=5%) : {len(sorotan)} — {memburuk} memburuk, "
                  f"{len(sorotan) - memburuk} membaik")
            print(f"Integritas     : {len(cek['temuan'])} temuan")
            print(f"\n-> {path}")
            return None

        self._run("flash report", self.log_kpi, work)

    # --------------------------------------------------------------- ekspor
    def _export(self, key: str) -> None:
        frame = self.results.get(key)
        if frame is None or len(frame) == 0:
            messagebox.showwarning("Belum ada hasil",
                                   "Jalankan dulu sebelum mengekspor.")
            return
        out_dir = Path(self.p_output.get() or APP_DIR / "output")
        out_dir.mkdir(parents=True, exist_ok=True)
        target = filedialog.asksaveasfilename(
            initialdir=str(out_dir), defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")])
        if not target:
            return
        # asksaveasfilename sudah menanyakan timpa di Windows, tapi tidak di
        # semua sistem — periksa sendiri supaya perilakunya sama di mana pun.
        if Path(target).exists() and not messagebox.askyesno(
                "Timpa berkas?", f"{Path(target).name} sudah ada. Timpa?"):
            return
        log = self.log_kpi if key == "kpi" else self.log_data

        def work():
            from core.archive import query as pq
            pq.write_output(frame, Path(target), "DATA")
            return None

        self._run("ekspor", log, work)


class _QueueStream(io.TextIOBase):
    """Alirkan tulisan dari thread pekerja ke LogView lewat antrean."""

    def __init__(self, target_queue: queue.Queue, log: LogView):
        self.queue = target_queue
        self.log = log

    def write(self, chunk: str) -> int:
        if chunk:
            self.queue.put(("log", self.log, chunk))
        return len(chunk)

    def flush(self) -> None:
        return None


if __name__ == "__main__":
    App().mainloop()
