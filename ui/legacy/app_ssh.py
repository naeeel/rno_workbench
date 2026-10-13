# [F1] dipindah dari ssh_app/app_ssh.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
app_ssh.py — SSH Report (berdiri sendiri)
==========================================

App khusus laporan SSH. Tidak ada tab KPI monitoring, ingest, atau flash
report — itu urusan app arsip yang lain. Yang ada di sini hanya apa yang
dibutuhkan untuk menghasilkan draf sheet "4G KPI":

    Tab "Draf SSH"      — semua site ZMG sekaligus, rentang Before/After
                          dihitung otomatis dari MOCN Date di SSH Task Plan.
    Tab "Satu Site"     — satu site, rentang diisi sendiri. Untuk memeriksa
                          ulang satu site tanpa memproses seluruh plan.
    Tab "Siteref"       — konversi siteref .xlsb ke parquet.

App ini MEMBACA arsip parquet yang dihasilkan app ingest; ia tidak membuat
arsip sendiri. Yang ia butuhkan dari arsip hanya tabel obs.

Kenapa siteref dipisah dan dikonversi:
    Ambang QPSK/CQI/RANK2/SE dipatok per band, dan sumber band yang bisa
    dipercaya adalah kolom `Layer` di siteref — bukan tarikan PMOWS, yang
    sering tidak membawanya. Siteref aslinya .xlsb ratusan ribu baris dan
    lambat dibaca; dikonversi sekali ke parquet, sisanya jadi cepat.
"""

from __future__ import annotations

import io
import json
import queue
import sys
import threading
import traceback
from contextlib import redirect_stderr, redirect_stdout
from datetime import date, datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from ui.legacy import theme as T
from ui.legacy.date_picker import DateEntry

HERE = Path(__file__).resolve().parent

#: Pemisah beberapa path dalam satu kotak isian. Titik koma dipilih karena
#: tidak sah dalam nama berkas Windows, jadi tidak bisa tertukar dengan
#: bagian dari path.
SEPARATOR = " ; "
KONFIG = HERE / "config.json"

APP_DIR = Path(__file__).resolve().parent

BG, BG_CARD, BG_INPUT, BG_LIST = T.BG, T.BG_CARD, T.BG_INPUT, T.BG_LIST
FG, FG_DIM, BORDER = T.FG, T.FG_DIM, T.BORDER
ACCENT, ON_ACCENT = T.ACCENT, T.ON_ACCENT
OK, WARN, ERR = T.OK, T.WARN, T.ERR
FONT, FONT_BOLD, FONT_MONO = T.FONT, T.FONT_BOLD, T.FONT_MONO

TECHS = ["4G_XL", "4G_SF", "4G"]
GRAINS = ["1d", "1h"]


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


def label(master, text, colour=FG) -> tk.Label:
    return tk.Label(master, text=text, bg=BG_CARD, fg=colour, font=FONT)


class PathRow(tk.Frame):
    """Baris pemilih berkas/folder. kind='files' memilih BEBERAPA berkas."""

    def __init__(self, master, title: str, kind: str = "dir", width: int = 58):
        super().__init__(master, bg=BG_CARD)
        self.kind = kind
        tk.Label(self, text=title, bg=BG_CARD, fg=FG, font=FONT,
                 width=21, anchor="w").pack(side="left")
        self.var = tk.StringVar()
        entry(self, self.var, width).pack(side="left", padx=(0, 6), ipady=3)
        Button(self, "Pilih", self.browse).pack(side="left")

    def browse(self) -> None:
        current = self.var.get().split(SEPARATOR)[0] or str(APP_DIR)
        if Path(current).is_file():
            current = str(Path(current).parent)
        if self.kind == "dir":
            chosen = filedialog.askdirectory(initialdir=current)
        elif self.kind == "files":
            # Tarikan datang berempat sekaligus (4G/5G x Daily/Busy Hour),
            # jadi memaksa memilih satu per satu hanya menambah langkah.
            berkas = filedialog.askopenfilenames(initialdir=current)
            chosen = SEPARATOR.join(berkas) if berkas else ""
        else:
            chosen = filedialog.askopenfilename(initialdir=current)
        if chosen:
            self.var.set(chosen)

    def daftar(self) -> list[str]:
        """Isi baris ini sebagai daftar path."""
        return [x.strip() for x in self.var.get().split(SEPARATOR) if x.strip()]

    def get(self) -> str:
        return self.var.get().strip()

    def set(self, value: str) -> None:
        self.var.set(value or "")


class LogView(tk.Frame):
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

    def tahap_terakhir(self) -> str:
        """Baris [INFO] terakhir — dipakai sebagai teks status yang berjalan.

        Persentase tidak dipakai karena lama tiap tahap tidak diketahui di
        muka; menyebut tahapnya ("membaca arsip", "memetakan kolom") lebih
        menolong daripada angka yang dikarang.
        """
        isi = self.text.get("1.0", "end").rstrip().splitlines()
        for baris in reversed(isi[-40:]):
            teks = baris.strip()
            if teks.startswith("[INFO]"):
                return teks[6:].strip()[:70]
        return ""

    def ringkas_hasil(self) -> str:
        """Baris hasil terakhir, untuk status akhir yang menyebut apa yang terjadi."""
        isi = self.text.get("1.0", "end").rstrip().splitlines()
        for baris in reversed(isi[-25:]):
            teks = baris.strip()
            if teks.startswith(("[TIDAK BISA DILANJUTKAN]", "[GAGAL]")):
                return "gagal — lihat log"
            if any(teks.startswith(k) for k in ("Workable", "Need Check",
                                                "Not Workable", "Data Kosong")):
                return "selesai — " + teks[:60]
        return ""

    @staticmethod
    def _tag_for(line: str) -> str:
        lowered = line.lower()
        if any(k in lowered for k in ("[gagal]", "[tidak bisa dilanjutkan]",
                                      "traceback", "error", "not pass")):
            return "err"
        if any(k in lowered for k in ("[catatan]", "dilewati", "belum")):
            return "warn"
        if any(k in lowered for k in ("selesai", "->", "pass")):
            return "ok"
        return "dim"

    def write(self, line: str) -> None:
        self.text.insert("end", line, self._tag_for(line))
        self.text.see("end")

    def clear(self) -> None:
        self.text.delete("1.0", "end")


class _QueueStream(io.TextIOBase):
    """Alirkan print() dari thread pekerja ke LogView lewat antrean."""

    def __init__(self, box: queue.Queue):
        self.box = box

    def write(self, text: str) -> int:
        if text:
            self.box.put(text)
        return len(text)


# --------------------------------------------------------------------------
# Aplikasi
# --------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SSH Report")
        self.geometry("1080x740")
        self.configure(bg=BG)
        T.apply(self)

        self.cancel = threading.Event()
        self.busy = False

        top = tk.Frame(self, bg=BG)
        top.pack(fill="x", padx=8, pady=(8, 0))
        shared = Card(top, "Berkas bersama")
        shared.pack(fill="x")
        self.p_archive = PathRow(shared.body, "Arsip (folder parquet)", "dir")
        self.p_archive.pack(fill="x", pady=2)
        self.p_archive.set(str(APP_DIR / "archive"))
        self.p_siteref = PathRow(shared.body, "Siteref (.json cache / .parquet / .xlsb)", "file")
        self.p_siteref.pack(fill="x", pady=2)
        self.p_sample = PathRow(shared.body, "Profil KPI (.csv)", "file")
        self.p_sample.pack(fill="x", pady=2)
        self.p_sample.set(str(APP_DIR / "profil_ssh_4g_EXP.csv"))
        self.p_mapping = PathRow(shared.body, "Tabel pemetaan (.csv)", "file")
        self.p_mapping.pack(fill="x", pady=2)
        self.p_mapping.set(str(APP_DIR / "kpi_mapping_4g.csv"))
        self.p_output = PathRow(shared.body, "Folder keluaran", "dir")
        self.p_output.pack(fill="x", pady=2)
        self.p_output.set(str(APP_DIR / "output"))
        tk.Label(shared.body, justify="left", bg=BG_CARD, fg=T.FG_MUTED,
                 font=T.FONT_SMALL, anchor="w",
                 text=("Siteref adalah sumber band (kolom Layer) untuk ambang "
                       "QPSK/CQI/RANK2/SE per band. Kalau dikosongkan, band "
                       "diambil dari kolom band di arsip — sering kosong, dan "
                       "KPI per band jadi tidak terisi.\n"
                       "Untuk siteref .xlsb, konversi dulu di tab Siteref agar "
                       "tidak lambat setiap kali membuat draf."),
                 ).pack(fill="x", pady=(4, 0))

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)
        self._tab_siteref()
        self._tab_data()
        self._tab_workable()
        self._tab_batch()
        self._tab_single()

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", padx=8, pady=(0, 8))
        self.status = tk.Label(bar, text="siap", bg=BG, fg=FG_DIM, font=FONT,
                               anchor="w")
        self.status.pack(side="left")
        self.btn_cancel = Button(bar, "Batalkan", self._cancel)
        self.btn_cancel.pack(side="right")
        self.btn_cancel.configure(state="disabled")
        # Bar tak-tentu: lama tiap tahap tidak bisa diketahui di muka (tarikan
        # 53 ribu baris vs 500 baris beda jauh), jadi yang jujur ditampilkan
        # adalah "masih jalan", bukan persentase karangan. Tahap yang sedang
        # berjalan dibaca dari baris [INFO] terakhir di log.
        self.progress = ttk.Progressbar(bar, mode="indeterminate", length=160)
        self.progress.pack(side="right", padx=(0, 10))
        self.progress.pack_forget()

        self.muat_konfig()
        self.protocol("WM_DELETE_WINDOW", self._tutup)

    # ------------------------------------------------------ infrastruktur
    def _cancel(self) -> None:
        self.cancel.set()
        self.status.configure(text="membatalkan…")

    # ------------------------------------------------- ingat isian terakhir

    def _widget_tersimpan(self) -> dict:
        """Isian yang layak diingat: path dan pilihan, bukan hasil."""
        isi = {}
        for nama in dir(self):
            if nama.startswith(("p_", "v_")):
                widget = getattr(self, nama, None)
                if hasattr(widget, "get") and not callable(getattr(widget, "pack", None)):
                    isi[nama] = widget
                elif isinstance(widget, PathRow):
                    isi[nama] = widget
        return isi

    def muat_konfig(self) -> None:
        """Isi ulang path dan pilihan dari sesi sebelumnya.

        Satu berkas JSON di samping skrip sudah cukup; ini bukan data yang
        perlu basis data. Kegagalan membacanya TIDAK boleh menghalangi app
        terbuka — konfig itu kenyamanan, bukan syarat.
        """
        if not KONFIG.exists():
            return
        try:
            isi = json.loads(KONFIG.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return
        for nama, nilai in isi.get("isian", {}).items():
            widget = getattr(self, nama, None)
            if widget is None:
                continue
            try:
                if isinstance(widget, PathRow):
                    widget.set(nilai)
                elif isinstance(nilai, bool):
                    widget.set(nilai)
                else:
                    widget.set(nilai)
            except Exception:
                continue
        ukuran = isi.get("ukuran")
        if ukuran:
            try:
                self.geometry(ukuran)
            except Exception:
                pass

    def simpan_konfig(self) -> None:
        isian = {}
        for nama, widget in self._widget_tersimpan().items():
            try:
                nilai = widget.get()
            except Exception:
                continue
            if isinstance(nilai, str) and not nilai.strip():
                continue
            isian[nama] = nilai
        try:
            KONFIG.write_text(json.dumps(
                {"isian": isian, "ukuran": self.geometry()},
                indent=2, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass

    def _tutup(self) -> None:
        if self.busy and not messagebox.askyesno(
                "Masih berjalan",
                "Ada proses yang belum selesai. Menutup sekarang bisa "
                "meninggalkan berkas keluaran setengah jadi.\n\nTetap tutup?"):
            return
        self.simpan_konfig()
        self.destroy()

    def _run(self, name: str, log: LogView, work) -> None:
        """Jalankan `work` di thread terpisah, alirkan print()-nya ke `log`."""
        if self.busy:
            messagebox.showinfo("Sedang berjalan",
                                "Tunggu proses yang sekarang selesai dulu.")
            return
        self.busy = True
        self.cancel.clear()
        log.clear()
        self.status.configure(text=f"{name}…")
        self.progress.pack(side="right", padx=(0, 10))
        self.progress.start(12)
        self.btn_cancel.configure(state="normal")
        for button in Button.registry:
            button.configure(state="disabled")

        box: queue.Queue = queue.Queue()

        def runner():
            stream = _QueueStream(box)
            try:
                with redirect_stdout(stream), redirect_stderr(stream):
                    work()
            except Exception as salah:
                # Traceback mentah bukan sesuatu yang bisa ditindaklanjuti
                # pemakai. Yang berguna biasanya hanya baris terakhirnya;
                # sisanya menenggelamkan pesan itu. Jadi: ringkasan yang jelas
                # ke layar, traceback penuh ke berkas untuk ditelusuri nanti.
                diduga = salah.__class__.__name__ == "DataTidakAda"
                if diduga:
                    box.put(f"\n[TIDAK BISA DILANJUTKAN]\n{salah}\n")
                else:
                    jejak = APP_DIR / "galat.log"
                    try:
                        with jejak.open("a", encoding="utf-8") as berkas:
                            berkas.write(f"\n=== {datetime.now():%Y-%m-%d %H:%M:%S} "
                                         f"| {name} ===\n")
                            berkas.write(traceback.format_exc())
                        simpan = f"Rincian teknisnya ditulis ke {jejak.name}."
                    except OSError:
                        simpan = "Rincian teknisnya tidak bisa ditulis ke berkas."
                    box.put(f"\n[GAGAL] {salah.__class__.__name__}: {salah}\n"
                            f"{simpan}\n"
                            "Kalau tidak jelas, kirimkan berkas itu beserta "
                            "berkas masukan yang dipakai.\n")
            finally:
                box.put(None)

        threading.Thread(target=runner, daemon=True).start()

        def drain():
            selesai = False
            while True:
                try:
                    chunk = box.get_nowait()
                except queue.Empty:
                    break
                if chunk is None:
                    selesai = True
                    break
                log.write(chunk)
                tahap = log.tahap_terakhir()
                if tahap:
                    self.status.configure(text=f"{name}: {tahap}")
            if selesai:
                self.busy = False
                self.progress.stop()
                self.progress.pack_forget()
                # "selesai" saja tidak memberi tahu apa-apa. Baris terakhir log
                # yang berisi hasil jauh lebih berguna sebagai status akhir.
                self.status.configure(text=log.ringkas_hasil() or "selesai")
                self.btn_cancel.configure(state="disabled")
                for button in Button.registry:
                    button.configure(state="normal")
            else:
                self.after(80, drain)

        self.after(80, drain)

    def _shared_ok(self, perlu_siteref: bool = False):
        """
        Periksa berkas bersama. Kembalikan dict path kalau lengkap, None kalau
        tidak — pesannya sudah ditampilkan ke pengguna.
        """
        archive = Path(self.p_archive.get())
        sample = Path(self.p_sample.get())
        mapping = Path(self.p_mapping.get())
        siteref = self.p_siteref.get()

        if not archive.is_dir():
            messagebox.showwarning("Arsip tidak ada",
                                   f"Folder arsip tidak ditemukan:\n{archive}")
            return None
        if not any(archive.rglob("*.parquet")):
            messagebox.showwarning(
                "Arsip kosong",
                "Tidak ada berkas .parquet di folder arsip, jadi draf tidak "
                "bisa diisi.\n\nJalankan ingest lebih dulu di app arsip.")
            return None
        if not sample.exists():
            messagebox.showwarning("Profil KPI tidak ada",
                                   f"Tidak menemukan {sample}.")
            return None
        if not mapping.exists():
            messagebox.showwarning("Tabel pemetaan tidak ada",
                                   f"Tidak menemukan {mapping}.")
            return None
        if siteref and not Path(siteref).exists():
            messagebox.showwarning("Siteref tidak ada",
                                   f"Tidak menemukan {siteref}.")
            return None
        if not siteref:
            # Bukan kesalahan mutlak: KPI non-band tetap terisi. Tapi 16 dari
            # 47 baris KPI akan kosong, dan itu harus disadari sebelum jalan,
            # bukan ditemukan belakangan di hasilnya.
            if not messagebox.askyesno(
                    "Siteref belum dipilih",
                    "Tanpa siteref, band diambil dari kolom band di arsip yang "
                    "sering kosong — 16 baris KPI per band (QPSK/CQI/RANK2/SE) "
                    "kemungkinan besar tidak terisi.\n\nTetap lanjutkan?"):
                return None
        return {"archive": archive, "sample": sample, "mapping": mapping,
                "siteref": Path(siteref) if siteref else None}

    def _out_dir(self) -> Path:
        out = Path(self.p_output.get() or APP_DIR / "output")
        out.mkdir(parents=True, exist_ok=True)
        return out

    # ------------------------------------------------------- tab Draf SSH
    def _tab_batch(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="Draf SSH (ZMG)")

        info = Card(page, "Semua site ZMG sekaligus")
        info.pack(fill="x", padx=8, pady=8)
        tk.Label(
            info.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
            text=("Rentang Before/After tidak diisi manual. Untuk tiap site "
                  "dihitung dari MOCN Date di SSH Task Plan:\n"
                  "  After  = MOCN Date s/d tanggal 'sampai' di bawah\n"
                  "  Before = sepanjang After, mentok 30 hari, berakhir H-1 "
                  "dari MOCN Date\n"
                  "Hanya Partner = ZMG yang diproses. Hasilnya satu berkas: "
                  "satu sheet per site, plus sheet Ringkasan dan Dilewati.\n"
                  "Vonis di draf ini USULAN — periksa sebelum dipakai."),
        ).pack(fill="x")

        card = Card(page, "Masukan")
        card.pack(fill="x", padx=8, pady=(0, 4))
        self.p_plan = PathRow(card.body, "SSH Task Plan (.xlsx)", "file")
        self.p_plan.pack(fill="x", pady=2)

        line = tk.Frame(card.body, bg=BG_CARD)
        line.pack(fill="x", pady=3)
        label(line, "sheet plan").pack(side="left")
        self.v_sheet = tk.StringVar(value="SSH Sitelist")
        entry(line, self.v_sheet, 16).pack(side="left", padx=(4, 14), ipady=3)
        label(line, "tech").pack(side="left")
        self.v_tech = tk.StringVar(value="4G_XL")
        ttk.Combobox(line, textvariable=self.v_tech, values=TECHS, width=10,
                     state="readonly").pack(side="left", padx=(4, 14))
        label(line, "sumber").pack(side="left")
        self.v_grain = tk.StringVar(value="1d")
        ttk.Combobox(line, textvariable=self.v_grain, values=GRAINS, width=8,
                     state="readonly").pack(side="left", padx=(4, 14))

        line2 = tk.Frame(card.body, bg=BG_CARD)
        line2.pack(fill="x", pady=3)
        label(line2, "After dihitung sampai").pack(side="left")
        self.v_sampai = tk.StringVar(value=date.today().isoformat())
        DateEntry(line2, self.v_sampai).pack(side="left", padx=(4, 14))
        label(line2, "retensi PMOWS (hari)").pack(side="left")
        self.v_retensi = tk.StringVar(value="90")
        entry(line2, self.v_retensi, 5).pack(side="left", padx=(4, 14), ipady=3)
        Button(line2, "Buat draf gabungan", self._run_batch,
               primary=True).pack(side="right")
        Button(line2, "Simpan daftar site", self._save_site_list).pack(
            side="right", padx=(0, 6))
        Button(line2, "Lihat daftar site", self._show_site_list).pack(
            side="right", padx=(0, 6))
        Button(line2, "Buat TQL", self._make_tql).pack(side="right", padx=(0, 6))

        log_card = Card(page, "Log")
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_batch = LogView(log_card.body, height=16)
        self.log_batch.pack(fill="both", expand=True)

    def _load_plan(self):
        """Baca plan, kembalikan (site_list, dilewati) atau None kalau gagal."""
        plan = self.p_plan.get()
        if not plan or not Path(plan).exists():
            messagebox.showwarning(
                "SSH Task Plan belum dipilih",
                "Pilih berkas SSH Task Plan (.xlsx). Dari situ daftar site ZMG "
                "dan MOCN Date-nya dibaca.")
            return None
        try:
            from core.ssh import batch as ssh_batch
            return ssh_batch.load_zmg_plan(Path(plan), self.v_sheet.get() or "SSH Sitelist")
        except SystemExit as error:
            messagebox.showwarning("Plan tidak terbaca", str(error))
            return None

    def _show_site_list(self) -> None:
        """
        Tampilkan Site ID yang akan diquery ke PMOWS, plus rentang tanggal
        menyeluruh yang harus tercakup tarikannya. Ini langkah pertama:
        PMOWS ditarik manual memakai daftar ini, baru hasilnya dimasukkan
        lewat tab Data PMOWS.
        """
        hasil = self._load_plan()
        if hasil is None:
            return
        site_list, dilewati = hasil
        try:
            sampai = date.fromisoformat(self.v_sampai.get())
        except ValueError:
            messagebox.showwarning("Tanggal tidak sah",
                                   f"'{self.v_sampai.get()}' bukan tanggal YYYY-MM-DD.")
            return
        try:
            retensi = int(self.v_retensi.get())
        except ValueError:
            messagebox.showwarning("Retensi tidak sah",
                                   f"'{self.v_retensi.get()}' bukan angka hari.")
            return

        from core.ssh import batch as ssh_batch
        rentang = ssh_batch.tanggal_diperlukan(site_list, sampai, retensi)
        log = self.log_batch
        log.clear()
        log.write(f"Site {ssh_batch.PARTNER_DIPAKAI} dengan MOCN Date : "
                  f"{len(site_list)}\n")
        log.write(f"Dilewati (MOCN Date kosong)        : {len(dilewati)}\n\n")
        if rentang:
            hari = (date.fromisoformat(rentang[1]) - date.fromisoformat(rentang[0])).days + 1
            log.write(f"Tarikan PMOWS harus mencakup: {rentang[0]} s/d {rentang[1]} "
                      f"({hari:,} hari)\n")
            if hari > 400:
                log.write("[catatan] rentangnya sangat panjang karena ada site "
                          "dengan MOCN Date lama. Saring plan-nya kalau hanya "
                          "site baru yang mau diproses.\n")
            log.write("\n")
        log.write("Site ID untuk difilter di PMOWS:\n")
        for entry_item in site_list:
            log.write(f"  {entry_item['site_id']:<24} MOCN {entry_item['mocn_date']}\n")
        log.write(f"\nPakai 'Simpan daftar site' untuk menyimpannya sebagai "
                  f".txt (satu per baris, siap ditempel ke PMOWS).\n")

    def _save_site_list(self) -> None:
        hasil = self._load_plan()
        if hasil is None:
            return
        site_list, _ = hasil
        if not site_list:
            messagebox.showinfo("Kosong", "Tidak ada site ZMG dengan MOCN Date.")
            return
        target = filedialog.asksaveasfilename(
            initialdir=str(self._out_dir()), initialfile="site_untuk_pmows.txt",
            defaultextension=".txt",
            filetypes=[("Teks (satu per baris)", "*.txt"), ("Excel", "*.xlsx")])
        if not target:
            return
        from core.ssh import batch as ssh_batch
        path = ssh_batch.export_site_list(site_list, Path(target))
        messagebox.showinfo("Tersimpan",
                            f"{len(site_list)} Site ID disimpan ke:\n{path}")

    def _make_tql(self) -> None:
        """
        TQL dibuat dari site yang SUDAH LOLOS filter retensi (site yang
        sebenarnya akan diproses run()), bukan seluruh site mentah di plan
        — supaya PMOWS tidak ditarik untuk site yang datanya toh nanti
        dilewati karena Before-nya kedaluwarsa.
        """
        hasil = self._load_plan()
        if hasil is None:
            return
        site_list, _ = hasil
        siteref = self.p_siteref.get()
        if not siteref or not Path(siteref).exists():
            messagebox.showwarning(
                "Siteref belum dipilih",
                "TQL dibangun dari siteref (MOEntity + Operator per Site ID). "
                "Pilih siteref dulu di Berkas bersama.")
            return
        try:
            sampai = date.fromisoformat(self.v_sampai.get())
            retensi = int(self.v_retensi.get())
        except ValueError:
            messagebox.showwarning("Tanggal/retensi tidak sah",
                                   "Periksa isian 'sampai' dan 'retensi PMOWS'.")
            return

        target = filedialog.asksaveasfilename(
            initialdir=str(self._out_dir()), initialfile="TQL_4G.txt",
            defaultextension=".txt", filetypes=[("Teks", "*.txt")])
        if not target:
            return

        def work():
            from core.ssh import batch as ssh_batch
            from core.ssh import tql_tool as tql_tool
            ids = ssh_batch.site_ids_terpakai(site_list, sampai, retensi)
            print(f"Site yang dipakai (lolos retensi) : {len(ids)} dari "
                  f"{len(site_list)} di plan\n")
            hasil = tql_tool.generate_tql(ids, Path(siteref))
            path = tql_tool.write_tql(hasil, Path(target))
            print(f"TQL XL : {hasil['xl_count']} base entity ID")
            print(f"TQL SF : {hasil['sf_count']} nama cell")
            if hasil["tidak_ditemukan"]:
                print(f"\nTidak ditemukan di siteref ({len(hasil['tidak_ditemukan'])}):")
                for s in hasil["tidak_ditemukan"]:
                    print(f"  {s}")
            if hasil["anomali"]:
                print(f"\nAnomali ({len(hasil['anomali'])}) — Operator tidak sejalan "
                      "dengan pola nama, tidak dipaksa masuk kelompok manapun:")
                for item in hasil["anomali"]:
                    print(f"  {item['entity']:<28} operator={item['operator']!r} "
                          f"— {item['alasan']}")
            print(f"\n-> {path}")

        self._run("membuat TQL", self.log_batch, work)

    def _run_batch(self) -> None:
        shared = self._shared_ok()
        if shared is None:
            return
        plan = self.p_plan.get()
        if not plan or not Path(plan).exists():
            messagebox.showwarning(
                "SSH Task Plan belum dipilih",
                "Pilih berkas SSH Task Plan (.xlsx). Dari situ daftar site ZMG "
                "dan MOCN Date-nya dibaca.")
            return
        try:
            sampai = date.fromisoformat(self.v_sampai.get())
        except ValueError:
            messagebox.showwarning("Tanggal tidak sah",
                                   f"'{self.v_sampai.get()}' bukan tanggal YYYY-MM-DD.")
            return
        try:
            retensi = int(self.v_retensi.get())
        except ValueError:
            messagebox.showwarning("Retensi tidak sah",
                                   f"'{self.v_retensi.get()}' bukan angka hari.")
            return

        target = filedialog.asksaveasfilename(
            initialdir=str(self._out_dir()), initialfile="Draf_SSH_ZMG.xlsx",
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not target:
            return

        sheet = self.v_sheet.get() or "SSH Sitelist"
        tech, grain = self.v_tech.get(), self.v_grain.get()
        cancel = self.cancel

        def work():
            from core.ssh import siteref_tool as siteref_tool
            from core.ssh import batch as ssh_batch
            lookup = siteref_tool.band_lookup(shared["siteref"])
            if lookup:
                print(f"Siteref   : {len(lookup):,} cell dengan band.")
            else:
                print("Siteref   : tidak dipakai — KPI per band mungkin kosong.")

            site_list, dilewati = ssh_batch.load_zmg_plan(Path(plan), sheet)
            print(f"Site ZMG  : {len(site_list)} dengan MOCN Date, "
                  f"{len(dilewati)} dilewati dari plan.\n")
            if not site_list:
                print("Tidak ada site ZMG yang bisa diproses.")
                return

            hasil = ssh_batch.run(
                shared["archive"], shared["sample"], shared["mapping"],
                site_list, dilewati, sampai, tech, grain, Path(target),
                should_cancel=cancel.is_set, report=print, band_lookup=lookup,
                retensi_hari=retensi)
            if hasil is None:
                print("\nDibatalkan.")
                return
            path, ringkasan, dilewati_akhir = hasil
            print(f"\nSite ditulis  : {len(ringkasan)}")
            print(f"Site dilewati : {len(dilewati_akhir)}")
            print(f"Vonis usulan  : {sum(r['pass'] for r in ringkasan)} PASS, "
                  f"{sum(r['not_pass'] for r in ringkasan)} NOT PASS")
            print(f"\n-> {path}")
            print("Vonis di draf ini USULAN — periksa dulu, pakai kolom "
                  "Override kalau keputusannya berbeda.")

        self._run("draf SSH", self.log_batch, work)

    # ------------------------------------------------------ tab Satu Site
    def _tab_single(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="Satu Site")

        info = Card(page, "Satu site, rentang diisi sendiri")
        info.pack(fill="x", padx=8, pady=8)
        tk.Label(
            info.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
            text=("Untuk memeriksa ulang satu site tanpa memproses seluruh "
                  "plan, atau kalau rentangnya memang perlu berbeda dari "
                  "aturan otomatis."),
        ).pack(fill="x")

        card = Card(page, "Masukan")
        card.pack(fill="x", padx=8, pady=(0, 4))
        line = tk.Frame(card.body, bg=BG_CARD)
        line.pack(fill="x", pady=3)
        label(line, "site_id").pack(side="left")
        self.v_site = tk.StringVar()
        entry(line, self.v_site, 20).pack(side="left", padx=(4, 14), ipady=3)
        label(line, "tech").pack(side="left")
        self.v_tech1 = tk.StringVar(value="4G_XL")
        ttk.Combobox(line, textvariable=self.v_tech1, values=TECHS, width=10,
                     state="readonly").pack(side="left", padx=(4, 14))
        label(line, "sumber").pack(side="left")
        self.v_grain1 = tk.StringVar(value="1d")
        ttk.Combobox(line, textvariable=self.v_grain1, values=GRAINS, width=8,
                     state="readonly").pack(side="left", padx=(4, 14))

        line2 = tk.Frame(card.body, bg=BG_CARD)
        line2.pack(fill="x", pady=3)
        self.v_b1, self.v_b2 = tk.StringVar(), tk.StringVar()
        self.v_a1, self.v_a2 = tk.StringVar(), tk.StringVar()
        label(line2, "Before").pack(side="left")
        DateEntry(line2, self.v_b1).pack(side="left", padx=(4, 4))
        label(line2, "s/d").pack(side="left")
        DateEntry(line2, self.v_b2).pack(side="left", padx=(4, 18))
        label(line2, "After").pack(side="left")
        DateEntry(line2, self.v_a1).pack(side="left", padx=(4, 4))
        label(line2, "s/d").pack(side="left")
        DateEntry(line2, self.v_a2).pack(side="left", padx=(4, 14))
        Button(line2, "Buat draf", self._run_single, primary=True).pack(side="right")

        log_card = Card(page, "Log")
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_single = LogView(log_card.body, height=16)
        self.log_single.pack(fill="both", expand=True)

    def _run_single(self) -> None:
        shared = self._shared_ok()
        if shared is None:
            return
        w = [self.v_b1.get(), self.v_b2.get(), self.v_a1.get(), self.v_a2.get()]
        if not all(w):
            messagebox.showwarning("Rentang belum lengkap",
                                   "Isi rentang Before dan After.")
            return
        if w[0] > w[1] or w[2] > w[3]:
            messagebox.showwarning(
                "Rentang terbalik",
                "Tanggal awal melewati tanggal akhir. Periksa lagi rentang "
                "Before dan After.")
            return
        if w[2] < w[1] and not messagebox.askyesno(
                "After mendahului Before",
                f"Rentang After ({w[2]}) mulai sebelum Before berakhir ({w[1]}).\n\n"
                "Biasanya ini salah isi. Tetap lanjutkan?"):
            return

        site = self.v_site.get().strip() or None
        target = filedialog.asksaveasfilename(
            initialdir=str(self._out_dir()),
            initialfile=f"Draf_SSH_{site or 'semua'}.xlsx",
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not target:
            return

        tech, grain = self.v_tech1.get(), self.v_grain1.get()
        before, after = (w[0], w[1]), (w[2], w[3])
        cancel = self.cancel

        def work():
            from core.ssh import siteref_tool as siteref_tool
            from core.ssh import draft as ssh_draft
            lookup = siteref_tool.band_lookup(shared["siteref"])
            if lookup:
                print(f"Siteref: {len(lookup):,} cell dengan band.\n")
            baris, sectors, belum = ssh_draft.build(
                shared["archive"], shared["sample"], shared["mapping"],
                before, after, site, tech, grain,
                should_cancel=cancel.is_set, band_lookup=lookup)
            if not sectors:
                print("Tidak ada data di arsip untuk cakupan itu.")
                print("Periksa rentang tanggal, filter site, dan pilihan sumber.")
                return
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

        self._run("draf satu site", self.log_single, work)

    # ----------------------------------------------------- tab Data PMOWS
    def _tab_data(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="Data PMOWS")

        info = Card(page, "Masukkan hasil tarikan PMOWS ke arsip")
        info.pack(fill="x", padx=8, pady=8)
        tk.Label(
            info.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
            text=("Inilah pintu masuk data. Urutannya:\n"
                  "  1. Tab Draf SSH → 'Lihat/Simpan daftar site' → tarik PMOWS "
                  "untuk site dan rentang tanggal itu\n"
                  "  2. Berkas hasil tarikan (.csv/.xlsx/.xlsb) dimasukkan di "
                  "sini\n"
                  "  3. Baru draf SSH bisa dibuat\n\n"
                  "Teknologi dibaca dari NAMA BERKAS (mis. mengandung 4G_XL), "
                  "jadi jangan diganti-ganti namanya. Berkas dengan isi yang "
                  "identik dilewati otomatis, jadi aman kalau tidak sengaja "
                  "dimasukkan dua kali."),
        ).pack(fill="x")

        card = Card(page, "Berkas tarikan")
        card.pack(fill="x", padx=8, pady=(0, 4))
        self.lst_files = tk.Listbox(
            card.body, height=6, bg=BG_LIST, fg=FG, font=FONT_MONO,
            relief="flat", highlightthickness=1, highlightbackground=BORDER,
            selectmode="extended")
        self.lst_files.pack(fill="x", pady=(2, 4))

        line = tk.Frame(card.body, bg=BG_CARD)
        line.pack(fill="x", pady=3)
        Button(line, "Tambah berkas", self._add_files).pack(side="left")
        Button(line, "Buang terpilih", self._drop_files).pack(side="left", padx=6)
        Button(line, "Kosongkan", lambda: self.lst_files.delete(0, "end")).pack(
            side="left")
        self.v_force = tk.BooleanVar(value=False)
        tk.Checkbutton(line, text="proses ulang walau sudah pernah masuk",
                       variable=self.v_force, bg=BG_CARD, fg=FG, font=FONT,
                       selectcolor=BG_INPUT, activebackground=BG_CARD,
                       activeforeground=FG, highlightthickness=0, bd=0,
                       ).pack(side="left", padx=(14, 0))
        Button(line, "Masukkan ke arsip", self._run_ingest,
               primary=True).pack(side="right")

        log_card = Card(page, "Log")
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_data = LogView(log_card.body, height=16)
        self.log_data.pack(fill="both", expand=True)

    def _add_files(self) -> None:
        chosen = filedialog.askopenfilenames(
            initialdir=str(APP_DIR),
            filetypes=[("Tarikan PMOWS", "*.csv *.xlsx *.xlsb *.xlsm *.txt"),
                       ("Semua", "*.*")])
        ada = set(self.lst_files.get(0, "end"))
        for path in chosen:
            if path not in ada:
                self.lst_files.insert("end", path)

    def _drop_files(self) -> None:
        for index in reversed(self.lst_files.curselection()):
            self.lst_files.delete(index)

    def _run_ingest(self) -> None:
        files = list(self.lst_files.get(0, "end"))
        if not files:
            messagebox.showwarning("Belum ada berkas",
                                   "Tambahkan berkas hasil tarikan PMOWS dulu.")
            return
        archive = Path(self.p_archive.get())
        catalog = APP_DIR / "indicator_catalog.parquet"
        if not catalog.exists():
            messagebox.showwarning(
                "Katalog indikator tidak ada",
                f"Tidak menemukan {catalog}.\n\nBerkas ini menentukan kolom "
                "PMOWS mana yang dikenali; tanpa itu tarikan tidak bisa "
                "dibaca.")
            return
        siteref = self.p_siteref.get()
        force = self.v_force.get()

        def work():
            import pandas as pd
            from core.archive import ingest as pmows_ingest
            archive.mkdir(parents=True, exist_ok=True)
            katalog = pd.read_parquet(catalog)
            ref = Path(siteref) if siteref else None
            if ref is None:
                print("[catatan] siteref tidak diisi — Site ID dan band mungkin "
                      "kosong di arsip.\n")
            hasil = []
            for path in files:
                hasil.append(pmows_ingest.ingest_one(
                    Path(path), katalog, archive, ref, "manual",
                    False, force, None))
            print(f"\nSelesai: {sum(1 for h in hasil if h)} dari {len(hasil)} "
                  f"berkas masuk ke {archive}")

        self._run("memasukkan data", self.log_data, work)

    # -------------------------------------------------------- tab Siteref
    def _tab_workable(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="Workable")

        info = Card(page, "Saring site yang layak dikerjakan")
        info.pack(fill="x", padx=8, pady=8)
        tk.Label(
            info.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
            text=("Dijalankan SEBELUM membuat draf: dari daftar tugas, tentukan "
                  "site mana yang KPI-nya sudah memenuhi ambang, supaya yang "
                  "belum tidak ikut ditarik.\n"
                  "Empat vonis, bukan dua:\n"
                  "  Workable     = semua KPI penentu terhitung dan lolos\n"
                  "  Not Workable = ada KPI penentu di bawah ambang\n"
                  "  Perlu Cek    = sebagian KPI penentu belum terhitung\n"
                  "  Data Kosong  = tidak ada KPI penentu sama sekali\n"
                  "Kolom kosong di hasil berarti TIDAK TERHITUNG, bukan nol.\n"
                  "Sheet plan yang benar biasanya daftar tugas harian ('4G'), "
                  "bukan 'SSH Sitelist' yang berisi ribuan baris master."),
        ).pack(fill="x")

        card = Card(page, "Sumber data")
        card.pack(fill="x", padx=8, pady=(0, 4))

        self.v_wk_sumber = tk.StringVar(value="tarikan")
        pilih = tk.Frame(card.body, bg=BG_CARD)
        pilih.pack(fill="x", pady=3)
        label(pilih, "sumber").pack(side="left")
        for teks, nilai in (("berkas tarikan langsung", "tarikan"),
                            ("arsip parquet", "arsip")):
            tk.Radiobutton(pilih, text=teks, value=nilai,
                           variable=self.v_wk_sumber, bg=BG_CARD, fg=FG,
                           selectcolor=BG_CARD, activebackground=BG_CARD,
                           font=FONT).pack(side="left", padx=(4, 12))

        tk.Label(card.body, justify="left", bg=BG_CARD, fg=T.FG_MUTED, font=FONT,
                 anchor="w",
                 text=("'berkas tarikan langsung' membaca hasil tarikan PMOWS apa "
                       "adanya. Pilih SEKALIGUS keempatnya — 4G/5G x Daily/Busy "
                       "Hour — jenisnya dikenali dari nama berkas "
                       "(..._4G_Daily, ..._5G_Busy_Hour). Berkas yang tidak "
                       "menyebut Daily/Busy Hour diabaikan dan disebut di log.\n"
                       "'arsip parquet' memakai Arsip + Siteref di Berkas "
                       "bersama, untuk data yang sudah dimasukkan."),
                 ).pack(fill="x", pady=(0, 4))

        # Daftar site: dari plan, atau ditempel langsung. Ditempel dipakai saat
        # daftar kerja datang dari luar plan (lintas area, gabungan beberapa
        # sumber) — di situ menuntut plan yang cocok hanya jadi penghalang.
        self.v_wk_asal = tk.StringVar(value="plan")
        asal = tk.Frame(card.body, bg=BG_CARD)
        asal.pack(fill="x", pady=3)
        label(asal, "daftar site").pack(side="left")
        for teks, nilai in (("dari SSH Task Plan", "plan"),
                            ("tempel sendiri", "tempel")):
            tk.Radiobutton(asal, text=teks, value=nilai,
                           variable=self.v_wk_asal, bg=BG_CARD, fg=FG,
                           selectcolor=BG_CARD, activebackground=BG_CARD,
                           font=FONT).pack(side="left", padx=(4, 12))
        Button(asal, "Buat TQL dari daftar ini", self._run_tql_workable
               ).pack(side="right")

        self.p_wk_tarikan = PathRow(
            card.body, "Berkas tarikan (boleh banyak)", "files")
        self.p_wk_tarikan.pack(fill="x", pady=2)
        self.p_wk_plan = PathRow(card.body, "SSH Task Plan (.xlsx)", "file")
        self.p_wk_plan.pack(fill="x", pady=2)
        self.p_wk_ran5g = PathRow(card.body, "RAN 5G (.xlsx)", "file")
        self.p_wk_ran5g.pack(fill="x", pady=2)

        tempel = tk.Frame(card.body, bg=BG_CARD)
        tempel.pack(fill="x", pady=(2, 0))
        label(tempel, "Site ID ditempel (satu per baris, atau dipisah koma/spasi)"
              ).pack(anchor="w")
        self.t_wk_sites = tk.Text(tempel, height=5, font=T.FONT_MONO,
                                  bg=T.BG_INPUT, fg=FG, relief="flat",
                                  insertbackground=FG)
        self.t_wk_sites.pack(fill="x", pady=(2, 0))

        line = tk.Frame(card.body, bg=BG_CARD)
        line.pack(fill="x", pady=3)
        label(line, "sheet plan").pack(side="left")
        self.v_wk_sheet = tk.StringVar(value="SSH Sitelist")  # dicari otomatis kalau tak ada
        entry(line, self.v_wk_sheet, 14).pack(side="left", padx=(4, 14), ipady=3)
        label(line, "partner").pack(side="left")
        self.v_wk_partner = tk.StringVar(value="ZMG")
        entry(line, self.v_wk_partner, 8).pack(side="left", padx=(4, 14), ipady=3)
        label(line, "tech").pack(side="left")
        self.v_wk_tech = tk.StringVar(value="4G_XL")
        ttk.Combobox(line, textvariable=self.v_wk_tech, values=TECHS, width=10,
                     state="readonly").pack(side="left", padx=(4, 14))

        line2 = tk.Frame(card.body, bg=BG_CARD)
        line2.pack(fill="x", pady=3)
        label(line2, "NAV min %").pack(side="left")
        self.v_wk_nav = tk.StringVar(value="99")
        entry(line2, self.v_wk_nav, 6).pack(side="left", padx=(4, 12), ipady=3)
        label(line2, "DL Thp min Mbps").pack(side="left")
        self.v_wk_thrp = tk.StringVar(value="5")
        entry(line2, self.v_wk_thrp, 6).pack(side="left", padx=(4, 12), ipady=3)
        label(line2, "sampai").pack(side="left")
        self.v_wk_sampai = tk.StringVar(value="")
        DateEntry(line2, self.v_wk_sampai).pack(side="left", padx=(4, 12))
        label(line2, "mundur (hari)").pack(side="left")
        self.v_wk_mundur = tk.StringVar(value="7")
        entry(line2, self.v_wk_mundur, 5).pack(side="left", padx=(4, 12), ipady=3)

        line3 = tk.Frame(card.body, bg=BG_CARD)
        line3.pack(fill="x", pady=3)
        self.v_wk_prio = tk.BooleanVar(value=True)
        tk.Checkbutton(line3, variable=self.v_wk_prio, bg=BG_CARD, fg=FG,
                       selectcolor=BG_CARD, activebackground=BG_CARD, font=FONT,
                       text="hanya daftar tugas harian (Prio P0-P3)").pack(side="left")
        label(line3, "— tanpa ini, seluruh master ikut dinilai (ratusan site)",
              T.FG_MUTED).pack(side="left", padx=(6, 14))

        line4 = tk.Frame(card.body, bg=BG_CARD)
        line4.pack(fill="x", pady=3)
        self.v_wk_tanpa_nav = tk.BooleanVar(value=False)
        tk.Checkbutton(line4, variable=self.v_wk_tanpa_nav, bg=BG_CARD, fg=FG,
                       selectcolor=BG_CARD, activebackground=BG_CARD, font=FONT,
                       text="vonis tanpa NAV (hanya DL Thp)").pack(side="left")
        label(line4, "— pakai kalau kolom NAV kosong di tarikan; "
                     "ini mengubah arti 'Workable'",
              T.FG_MUTED).pack(side="left", padx=(6, 0))
        Button(line4, "Buat laporan Workable", self._run_workable,
               primary=True).pack(side="right")

        log_card = Card(page, "Log")
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_wk = LogView(log_card.body, height=16)
        self.log_wk.pack(fill="both", expand=True)

    def _wk_sites_tempel(self) -> list[str]:
        """Site ID dari kotak tempel — dipisah baris, koma, titik koma, atau spasi."""
        import re as _re
        teks = self.t_wk_sites.get("1.0", "end")
        urut, sudah = [], set()
        for bagian in _re.split(r"[\s,;]+", teks):
            kunci = bagian.strip()
            if kunci and kunci not in sudah:
                sudah.add(kunci)
                urut.append(kunci)
        return urut

    def _run_tql_workable(self) -> None:
        """Bangun TQL dari daftar site yang sedang aktif di tab ini."""
        siteref = self.p_siteref.get()
        if not siteref or not Path(siteref).exists():
            messagebox.showwarning(
                "Siteref belum diisi",
                "TQL dibangun dari siteref (cell -> base entity ID).\n"
                "Isi 'Siteref' di Berkas bersama.")
            return

        asal = self.v_wk_asal.get()
        if asal == "tempel":
            ids = self._wk_sites_tempel()
            if not ids:
                messagebox.showwarning("Daftar kosong",
                                       "Tempel dulu Site ID-nya di kotak.")
                return
        else:
            plan = self.p_wk_plan.get()
            if not plan or not Path(plan).exists():
                messagebox.showwarning("Plan belum dipilih",
                                       "Pilih SSH Task Plan, atau ganti daftar "
                                       "site ke 'tempel sendiri'.")
                return
            ids = None

        sheet = self.v_wk_sheet.get().strip() or "SSH Sitelist"
        partner = self.v_wk_partner.get().strip()
        prio_saja = self.v_wk_prio.get()
        plan = self.p_wk_plan.get()

        target = filedialog.asksaveasfilename(
            initialdir=str(self._out_dir()), initialfile="TQL_4G.txt",
            defaultextension=".txt", filetypes=[("Teks", "*.txt")])
        if not target:
            return

        def work():
            from core.ssh import tql_tool as tql_tool
            from core.ssh import workable_status as ws

            daftar = ids
            if daftar is None:
                sites, _ = ws.baca_plan(Path(plan), sheet, partner or None,
                                        prio_saja=prio_saja)
                daftar = [s["site_id"] for s in sites]
                print(f"sheet '{sheet}': {len(daftar)} site dari plan"
                      + (" (Prio P0-P3)" if prio_saja else ""))
            else:
                print(f"daftar ditempel: {len(daftar)} site")

            if plan and Path(plan).exists():
                lima_g = ws.baca_sites_5g(Path(plan)) & set(daftar)
                if lima_g:
                    print(f"\n[PERINGATAN] {len(lima_g)} site di daftar ini punya "
                          "sisi 5G. TQL di bawah HANYA blok 4G —")
                    print("site 5G akan tertarik data 4G-nya saja, atau kosong "
                          "kalau murni 5G. Untuk 5G pakai generator TQL 5G "
                          "terpisah.")
                    for sid in sorted(lima_g)[:10]:
                        print(f"  {sid}")
                    if len(lima_g) > 10:
                        print(f"  … dan {len(lima_g) - 10} lagi")

            hasil = tql_tool.generate_tql(daftar, Path(siteref))
            path = tql_tool.write_tql(hasil, Path(target))
            print(f"\nTQL 4G XL : {hasil['xl_count']} base entity ID")
            print(f"TQL 4G SF : {hasil['sf_count']} nama cell")
            if hasil["tidak_ditemukan"]:
                print(f"\n{len(hasil['tidak_ditemukan'])} Site ID TIDAK ADA di "
                      "siteref — tidak masuk TQL:")
                for sid in hasil["tidak_ditemukan"][:20]:
                    print(f"  {sid}")
                if len(hasil["tidak_ditemukan"]) > 20:
                    print(f"  … dan {len(hasil['tidak_ditemukan']) - 20} lagi")
                print("Periksa apakah siteref sudah terbitan terbaru, atau "
                      "penamaan Site ID-nya berbeda.")
            if hasil["anomali"]:
                print(f"\n{len(hasil['anomali'])} baris anomali (lihat berkas).")
            print(f"\n{path}")
            print("Tempel blok TQL ke PMOWS, tarik datanya, lalu kembali ke tab "
                  "ini untuk menilai Workable.")

        self._run("membuat TQL", self.log_wk, work)

    def _run_workable(self) -> None:
        sumber = self.v_wk_sumber.get()
        asal = self.v_wk_asal.get()
        plan = self.p_wk_plan.get()
        sites_tempel = self._wk_sites_tempel() if asal == "tempel" else None
        if asal == "tempel":
            if not sites_tempel:
                messagebox.showwarning("Daftar kosong",
                                       "Tempel dulu Site ID-nya di kotak.")
                return
        elif not plan or not Path(plan).exists():
            messagebox.showwarning("Plan belum dipilih",
                                   "Pilih SSH Task Plan (.xlsx), atau ganti "
                                   "daftar site ke 'tempel sendiri'.")
            return

        if sumber == "tarikan":
            tarikan = self.p_wk_tarikan.daftar()
            if not self.p_siteref.get():
                messagebox.showwarning(
                    "Siteref belum diisi",
                    "Tarikan PMOWS mentah tidak membawa site id — kolom MSC "
                    "ada tapi kosong.\nIsi 'Siteref' di Berkas bersama supaya "
                    "cell bisa dipetakan ke site.")
                return
            hilang = [x for x in tarikan if not Path(x).exists()]
            if not tarikan or hilang:
                messagebox.showwarning(
                    "Berkas tarikan belum lengkap",
                    "Pilih berkas tarikan PMOWS (boleh beberapa sekaligus), "
                    "atau ganti sumber ke 'arsip parquet'."
                    + (f"\n\nTidak ditemukan:\n" + "\n".join(hilang)
                       if hilang else ""))
                return
        else:
            if not self.p_archive.get():
                messagebox.showwarning(
                    "Arsip belum diisi",
                    "Isi 'Arsip (folder parquet)' di Berkas bersama, atau "
                    "ganti sumber ke 'berkas tarikan langsung'.")
                return
            if not self.p_siteref.get():
                messagebox.showwarning(
                    "Siteref belum diisi",
                    "Mode arsip mencocokkan site lewat siteref, karena kolom "
                    "site_id di arsip bisa kosong. Isi 'Siteref' di Berkas "
                    "bersama.")
                return

        target = filedialog.asksaveasfilename(
            initialdir=str(self._out_dir()), initialfile="Workable_Status.xlsx",
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not target:
            return

        sheet = self.v_wk_sheet.get().strip() or "SSH Sitelist"
        prio_saja = self.v_wk_prio.get()
        partner = self.v_wk_partner.get().strip()
        tech = self.v_wk_tech.get()
        nav_min = float(self.v_wk_nav.get() or 99)
        thrp_min = float(self.v_wk_thrp.get() or 5)
        tanpa_nav = self.v_wk_tanpa_nav.get()
        sampai_text = self.v_wk_sampai.get().strip()
        mundur = int(self.v_wk_mundur.get() or 7)
        arsip = self.p_archive.get()
        siteref = self.p_siteref.get()
        ran5g = self.p_wk_ran5g.get()
        tarikan = self.p_wk_tarikan.daftar()

        def work():
            from core.ssh import workable_status as ws
            sites_5g: set = set()
            if sumber == "tarikan":
                from core.ssh import workable_v2 as v2
                berkas = v2.kenali_tarikan(tarikan)
                if berkas["lain"]:
                    print("diabaikan (nama tidak menyebut Daily/Busy Hour): "
                          + ", ".join(Path(x).name for x in berkas["lain"]))
                for kunci, label in (("4g_daily", "4G Daily"),
                                     ("4g_bh", "4G Busy Hour"),
                                     ("5g_daily", "5G Daily"),
                                     ("5g_bh", "5G Busy Hour")):
                    print(f"  {label:14s} {Path(berkas[kunci]).name if berkas[kunci] else '(tidak ada)'}")
                if not berkas["4g_daily"] and not berkas["5g_daily"]:
                    raise ws.DataTidakAda(
                        "Tidak ada tarikan Daily yang dikenali. Nama berkas "
                        "harus menyebut tech dan grain, mis. "
                        "'20260919_4G_Daily.csv'.")

                sites, lewat = ws.baca_plan(Path(plan), sheet, partner or None,
                                            prio_saja=prio_saja)
                print(f"sheet '{sheet}': {len(sites)} site dari plan"
                      + (" (Prio P0-P3)" if prio_saja else ""))

                ambang = dict(v2.AMBANG_BAWAAN)
                ambang["NAV (%)"] = nav_min
                ambang["DL Thp (Mbps)"] = thrp_min

                data = dict.fromkeys(
                    ["4g_harian", "4g_bh", "5g_harian", "5g_bh"], None)
                data.update(peta_4g_harian={}, peta_4g_bh={}, peta_5g_harian={},
                            peta_5g_bh={}, site_4g=set(), site_5g=set(),
                            site_5g_data=set())
                sr = Path(siteref) if siteref else None

                if berkas["4g_daily"]:
                    data["4g_harian"] = v2.siapkan_4g(Path(berkas["4g_daily"]), sr)
                    data["peta_4g_harian"] = v2.petakan(
                        data["4g_harian"], v2.KPI_4G_HARIAN)
                    data["site_4g"] = set(data["4g_harian"]["_site"].unique())
                if berkas["4g_bh"]:
                    data["4g_bh"] = v2.siapkan_4g(Path(berkas["4g_bh"]), sr)
                    data["peta_4g_bh"] = v2.petakan(data["4g_bh"], v2.KPI_4G_BH)
                    data["site_4g"] |= set(data["4g_bh"]["_site"].unique())
                elif data["4g_harian"] is not None:
                    data["4g_bh"] = data["4g_harian"].iloc[0:0]

                if berkas["5g_daily"]:
                    if not ran5g:
                        raise ws.DataTidakAda(
                            "Tarikan 5G perlu RAN 5G: tarikan 5G tidak punya "
                            "kolom MSC, jadi site-nya hanya bisa dicari lewat "
                            "RAN 5G. Isi 'RAN 5G' di tab ini.")
                    ref5 = v2.baca_ran_5g(Path(ran5g))
                    data["5g_harian"] = v2.siapkan_5g(
                        Path(berkas["5g_daily"]), ref5)
                    data["peta_5g_harian"] = v2.petakan(
                        data["5g_harian"], v2.KPI_5G_HARIAN)
                    data["site_5g"] = set(ref5["site"].unique())
                    data["site_5g_data"] = set(data["5g_harian"]["_site"].unique())
                    if berkas["5g_bh"]:
                        data["5g_bh"] = v2.siapkan_5g(
                            Path(berkas["5g_bh"]), ref5)
                        data["peta_5g_bh"] = v2.petakan(
                            data["5g_bh"], v2.KPI_5G_BH)
                    else:
                        data["5g_bh"] = data["5g_harian"].iloc[0:0]

                site_list = v2.susun(sites, data, ambang)
                dilaporkan = set(site_list["TowerID"])
                tata = {"4GD": v2.KOLOM_MENTAH_4G_HARIAN,
                        "4GBH": v2.KOLOM_MENTAH_4G_BH,
                        "5GD": v2.KOLOM_MENTAH_5G_HARIAN,
                        "5GBH": v2.KOLOM_MENTAH_5G_BH}
                mentah = {}
                for nama, kunci, pk in (("4GD", "4g_harian", "peta_4g_harian"),
                                        ("4GBH", "4g_bh", "peta_4g_bh"),
                                        ("5GD", "5g_harian", "peta_5g_harian"),
                                        ("5GBH", "5g_bh", "peta_5g_bh")):
                    f = data[kunci]
                    mentah[nama] = v2.sheet_mentah_tetap(
                        f if f is not None else pd.DataFrame(),
                        data[pk], dilaporkan, tata[nama])

                out = v2.tulis(Path(target), site_list, ambang, mentah, lewat)
                hitungan = site_list["Status Workable"].value_counts()
                print(f"\n{out}")
                for status in ("Workable", "Need Check", "Data Kosong"):
                    if status in hitungan:
                        print(f"  {status:<13} {hitungan[status]}")
                print("\nAngka ditulis sebagai rumus — buka di Excel untuk "
                      "melihat hasilnya. Ubah blok Threshold Control untuk "
                      "menghitung ulang vonis tanpa menjalankan app lagi.")
                return

            else:
                import pandas as pd
                if sites_tempel is not None:
                    sites = [{"site_id": s, "cluster": "", "remark": ""}
                             for s in sites_tempel]
                    lewat = []
                    print(f"daftar ditempel: {len(sites)} site")
                else:
                    sites, lewat = ws.baca_plan(Path(plan), sheet, partner or None,
                                                prio_saja=prio_saja)
                    sites_5g = ws.baca_sites_5g(Path(plan))
                    print(f"sheet '{sheet}': {len(sites)} site dari plan"
                          + (" (Prio P0-P3)" if prio_saja else ""))
                connection = ws.buka_arsip(Path(arsip))
                mapping = ws.baca_mapping(HERE / "kpi_mapping_4g.csv")

                if sampai_text:
                    sampai = date.fromisoformat(sampai_text)
                else:
                    baris = connection.execute(
                        "SELECT MAX(date) FROM obs WHERE tech = ?", [tech]).fetchone()
                    if not baris or baris[0] is None:
                        raise ws.DataTidakAda(
                            f"Arsip tidak punya baris untuk tech '{tech}'.")
                    sampai = pd.Timestamp(baris[0]).date()
                    print(f"'sampai' kosong -> pakai {sampai} (terakhir di arsip)")

                from core.ssh import siteref_tool as siteref_tool
                band_lookup = siteref_tool.band_lookup(Path(siteref))
                print(f"siteref: {len(band_lookup):,} cell terpetakan ke band")
                peta_c, tanpa_cell = ws.peta_cell(Path(siteref), sites)
                lewat.extend(tanpa_cell)
                tidak = {d["site_id"] for d in tanpa_cell}
                sites = [s for s in sites if str(s["site_id"]).strip() not in tidak]
                if not sites:
                    raise ws.DataTidakAda(
                        "Tidak ada Site ID dari plan yang ketemu di siteref.")
                print(f"{len(sites)} site -> {len(peta_c):,} cell")

                ambang = {"NAV (Day) %": nav_min, "DL Thp (BH) Mbps": thrp_min}
                site_list = ws.susun(connection, sites, peta_c, mapping, tech,
                                     sampai, mundur, ambang, band_lookup,
                                     sites_5g=sites_5g)
                mentah = {}
                label_tech = tech.split("_")[0]
                for grain, akhiran in (("1d", "D"), ("BH", "BH")):
                    mentah[f"{label_tech}{akhiran}"] = ws.tarik_mentah(
                        connection, peta_c, tech, grain, sampai, mundur, 100_000)
                meta = {"tech": tech, "sampai": sampai, "mundur": mundur,
                        "mapping": "kpi_mapping_4g.csv", "siteref": True}

            semua_ambang = ws.muat_ambang_profil(HERE / "profil_ssh_4g_EXP.csv")
            ambang_sel = {k: semua_ambang[n] for k, n in ws.PETA_PROFIL.items()
                          if n in semua_ambang}
            print(f"pewarnaan sel: {len(ambang_sel)} ambang dari profil SSH "
                  "(hijau = lolos, merah = tidak, kosong = tidak terhitung)")
            out = ws.tulis(Path(target), site_list, lewat, mentah, ambang, meta,
                           ambang_sel)
            hitungan = site_list["Status Workable"].value_counts()
            print(f"\n{out}")
            for status in ("Workable", "Not Workable", "Perlu Cek", "Data Kosong"):
                if status in hitungan:
                    print(f"  {status:<13} {hitungan[status]}")
            if lewat:
                print(f"  Dilewati      {len(lewat)} (lihat sheet Dilewati)")
            print("\nSite berstatus Workable itulah yang pantas dibuatkan draf "
                  "di tab 'Draf SSH (ZMG)'.")

        self._run("laporan workable", self.log_wk, work)

    def _tab_siteref(self) -> None:
        page = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(page, text="Siteref")

        info = Card(page, "Konversi siteref ke parquet")
        info.pack(fill="x", padx=8, pady=8)
        tk.Label(
            info.body, justify="left", bg=BG_CARD, fg=FG_DIM, font=FONT, anchor="w",
            text=("Siteref .xlsb dibaca baris demi baris lewat pyxlsb — lambat, "
                  "dan itu terulang setiap kali draf dibuat. Dikonversi sekali "
                  "ke parquet, pembacaan berikutnya jauh lebih cepat dan "
                  "berkasnya jauh lebih kecil.\n"
                  "Yang disimpan hanya kolom yang dipakai laporan SSH: "
                  "Cellname, Layer (band), TowerID, Sector, Operator, Vendor, "
                  "Cell MIMO, cluster, dan status.\n"
                  "Setelah selesai, isikan hasilnya di 'Siteref' pada Berkas "
                  "bersama di atas."),
        ).pack(fill="x")

        card = Card(page, "Masukan")
        card.pack(fill="x", padx=8, pady=(0, 4))
        self.p_sr_src = PathRow(card.body, "Siteref asli (.xlsb)", "file")
        self.p_sr_src.pack(fill="x", pady=2)

        line = tk.Frame(card.body, bg=BG_CARD)
        line.pack(fill="x", pady=3)
        label(line, "sheet").pack(side="left")
        self.v_sr_sheet = tk.StringVar(value="0")
        entry(line, self.v_sr_sheet, 16).pack(side="left", padx=(4, 14), ipady=3)
        label(line, "(nama sheet, atau 0 untuk yang pertama)",
              T.FG_MUTED).pack(side="left")
        Button(line, "Konversi", self._run_siteref, primary=True).pack(side="right")

        log_card = Card(page, "Log")
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_sr = LogView(log_card.body, height=16)
        self.log_sr.pack(fill="both", expand=True)

    def _run_siteref(self) -> None:
        src = self.p_sr_src.get()
        if not src or not Path(src).exists():
            messagebox.showwarning("Siteref belum dipilih",
                                   "Pilih berkas siteref (.xlsb/.xlsx/.csv).")
            return
        target = filedialog.asksaveasfilename(
            initialdir=str(self._out_dir()), initialfile="siteref.parquet",
            defaultextension=".parquet", filetypes=[("Parquet", "*.parquet")])
        if not target:
            return

        sheet_text = self.v_sr_sheet.get().strip() or "0"
        sheet = int(sheet_text) if sheet_text.isdigit() else sheet_text
        isi_otomatis = not self.p_siteref.get()

        def work():
            from core.ssh import siteref_tool as siteref_tool
            print(f"Membaca {Path(src).name} … (.xlsb besar bisa beberapa menit)")
            path, jumlah = siteref_tool.convert(Path(src), Path(target), sheet)
            awal = Path(src).stat().st_size / 1e6
            akhir = path.stat().st_size / 1e6
            print(f"{jumlah:,} cell -> {path}")
            print(f"{awal:,.1f} MB  ->  {akhir:,.1f} MB")

            frame = siteref_tool.read_siteref(path)
            print("\nSebaran band (kolom Layer):")
            from core.ssh import band_map as band_map
            for band, n in frame["band"].value_counts().items():
                kategori = band_map.category_of(band) or "TIDAK DIKENALI"
                print(f"  {str(band):<10} {n:>8,}   -> {kategori}")
            tak_dikenal = sorted({
                str(b) for b in frame["band"].unique()
                if band_map.category_of(b) is None})
            if tak_dikenal:
                print(f"\n[catatan] band tanpa kategori: {tak_dikenal}")
                print("Tambahkan di BAND_CATEGORY pada band_map.py kalau memang "
                      "perlu masuk ambang SSH.")
            if isi_otomatis:
                self.p_siteref.set(str(path))
                print("\nSiteref di Berkas bersama sudah diisi ke hasil ini.")

        self._run("konversi siteref", self.log_sr, work)


def main() -> None:
    if sys.platform == "win32":
        try:
            from ctypes import windll
            windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    App().mainloop()


if __name__ == "__main__":
    main()
