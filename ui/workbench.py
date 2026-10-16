#!/usr/bin/env python3
"""
ui/workbench.py — RNO Workbench, satu jendela (F2).

8 tab di atas core: Tracker · Siteref · Tarik · Data · Harian · KPI · SSH · Pengaturan.
Semua pekerjaan panjang lewat core.runtime (thread), UI hanya membaca antrean.
Log selalu terlihat di bawah. Tracker bisa memantau folder dan memuat ulang di latar.

    python -m ui.workbench
"""
from __future__ import annotations

import contextlib
import io
import json
import logging
import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from datetime import datetime, timedelta
from pathlib import Path
from tkinter import filedialog, ttk

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
STATE = Path(os.environ.get("RNO_WORKBENCH_STATE", ROOT / "state"))
os.environ.setdefault("RNO_WORKBENCH_STATE", str(STATE / "app_gui"))
SETTINGS = STATE / "workbench_settings.json"
APP_VERSION = "0.17-F10"
FONT, MONO = ("Segoe UI", 9), ("Consolas", 9)

from core import runtime  # noqa: E402
from ui import style as S  # noqa: E402
from core.runtime import Progress, run_job  # noqa: E402

log = logging.getLogger("rno")
DEFAULTS = {
    "archive": str(STATE / "archive"), "archive_prs": str(STATE / "archive_prs"), "tracker_store": str(STATE / "tracker"),
    "insight_store": str(STATE / "insight"), "library": str(STATE / "library"),
    "wholenet": str(STATE / "wholenet"), "catalog": str(ROOT / "data" / "indicator_catalog.parquet"),
    "siteref_cache": "", "rinjani": "", "ran5g": "", "tracker_watch": "", "ssv5g": "",
    "hygiene": "", "ta_ssh": "", "harian_in": "", "harian_out": str(STATE / "output"),
    "w36": "", "siteref_dir": str(STATE / "siteref"), "ssh_tracker": "", "ui": {},
    "prs_result": str(STATE / "prs_result"), "tdd_faktor": "0.66",
    # F5 arsip KPI harian: inbox pagi → Parquet; mentah disimpan raw_hari, hourly dihapus setelah hourly_hari
    "inbox_dir": str(STATE / "inbox"), "kpi_archive": str(STATE / "kpi"), "raw_dir": str(STATE / "raw"),
    "hourly_penuh": "30", "hourly_hari": "90", "raw_hari": "30",   # hourly: penuh ≤30 hari, busy hour 31–90, lalu hapus
    # Request → neighbor: berkas Tower/Lat/Long dipisah ';', berkas pertama didahulukan (disetujui user 14 Okt)
    "koordinat_site": "D:/KERJA/reference/JaboSeq.xlsx;D:/KERJA/reference/Rinjani_Internal_Clean_List.rinjani_cache.csv",
    "l700_lb": "0",              # Workable: L700 (Band 28) dinilai sebagai LB — OFF sampai keputusan PIC
    "closed_admin": "1",         # Workable: SSH Tracker 'Closed_<kode>' = issue selesai → Admin/Doc (menunggu konfirmasi)
    "template_terjadwal_lain": "",  # F8-6: template lain yang memang dijadwalkan di PRS (dipisah koma) → ikut proyeksi disk
    "tulis_arsip_lama": "0",     # F7-14: penulisan ganda ke arsip PMOWS lama dihentikan ("1" = saklar rollback darurat)
    "submission_plan": "",       # F6 D: Submission Plan harian (Site ID XL + Cluster) → Workable, hygiene mentah, TQL per cluster
    # F10-5 mesin hitung tunggal (core/kpi_trend = RNO_KPI_Trend): ambang & opsi hygiene mentah → Cfg
    "kt_ta_bobot": "tengah",     # bobot bin TA: 'tengah' (titik tengah, = NR_Average TA Dhika) | 'atas'
    "kt_ta_jauh_km": "3",        # kolom % TA > X km
    "kt_ta_p90": "1",            # kolom TA P90 (m)
    "kt_asm_ambang": "6",        # ASM imbalance > X dB (Hygiene 06 ASM > 6)
    "kt_asm_metode": "max-min",  # max-min | max-median | max-mean
    "kt_asm_abaikan": "-130",    # antena ≤ X dBm dianggap tidak terpakai
    "kt_nr_ni_max": "-105",      # NI 5G > X dBm = flag
    "kt_rssi_max": "-105",       # UL RSSI 4G > X dBm = flag
}


def load_settings() -> dict:
    try:
        return {**DEFAULTS, **json.loads(SETTINGS.read_text(encoding="utf-8"))}
    except (OSError, json.JSONDecodeError):
        return dict(DEFAULTS)


def save_settings(s: dict) -> None:
    STATE.mkdir(parents=True, exist_ok=True)
    SETTINGS.write_text(json.dumps(s, indent=1, ensure_ascii=False), encoding="utf-8")


class _QH(logging.Handler):
    def __init__(self, q):
        super().__init__()
        self.q = q

    def emit(self, r):
        self.q.put(("log", r.levelname, self.format(r)))


class _Stdout(io.TextIOBase):
    """Teruskan print() dari modul lama ke log."""
    def write(self, s):
        for line in s.splitlines():
            if line.strip():
                log.info(line.rstrip())
        return len(s)


def tree(parent, cols, widths=None, height=10):
    f = tk.Frame(parent, bg=S.PANEL)
    tv = ttk.Treeview(f, columns=cols, show="headings", height=height)
    S.tag_status(tv)
    for c in cols:
        tv.heading(c, text=c, anchor="w")
        tv.column(c, width=(widths or {}).get(c, 110), stretch=True, anchor="w")
    sb = ttk.Scrollbar(f, command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    tv.pack(fill="both", expand=True)
    return f, tv


def fill(tv, rows):
    """Isi tabel; baris yang memuat kata status (LULUS/GAGAL/…) diberi warna status."""
    tv.delete(*tv.get_children())
    for r in rows:
        vals = [("" if v is None else v) for v in r]
        tag = next((str(v) for v in vals if str(v) in S.STATUS), "")
        tv.insert("", "end", values=vals, tags=(tag,) if tag else ())


class _Tabs:
    """Antarmuka kecil ala ttk.Notebook (tabs/tab/select) di atas TabBar + bingkai bertumpuk."""
    def __init__(self, bar, frames):
        self.bar, self.frames = bar, frames

    def tabs(self):
        return list(range(len(self.frames)))

    def tab(self, i, key="text"):
        return list(self.frames)[i]

    def select(self, i):
        self.bar.select(list(self.frames)[i] if isinstance(i, int) else i)


def card(parent, title, **pack):
    c = S.Card(parent, title)
    c.pack(**({"fill": "both", "expand": True, "pady": (0, 10)} | pack))
    return c


class Workbench(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"RNO Workbench {APP_VERSION}")
        self.geometry("1440x900")
        self.s = load_settings()
        self.q = queue.Queue()
        h = _QH(self.q)
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S"))
        log.addHandler(h)
        log.setLevel(logging.INFO)
        # pembangun XML PRS memakai logger sendiri; diarahkan ke panel log yang sama
        px = logging.getLogger("prs_xml")
        px.addHandler(h)
        px.setLevel(logging.INFO)
        px.propagate = False
        self.busy = {}
        self.tracker_snap = None
        self.tracker_loaded_mtime = 0.0
        self._build()
        self._restore_ui()
        self._ui_ready = True
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._drain)
        self.after(2000, self._watch_tracker)
        log.info("RNO Workbench %s · state %s", APP_VERSION, STATE)
        self._preflight()
        self._load_tracker_saved()
        # sesudah jendela tampil: impor berat di thread latar yang jatuh tempo SAAT render pertama menahan render (GIL)
        self.after(4000, self._prewarm)
        self.after(6000, self._inbox_check)

    def _prewarm(self):
        """Modul berat diimpor di latar sesudah start. Impor pertama 0,6–1,8 s (Windows) dan beberapa handler
        (Harian, draf SSH) mengimpornya di thread UI saat tombol diklik → jendela membeku sekali (G2.10)."""
        def work():
            import importlib
            for m in ("pandas", "core.legacy.engine_v19", "core.query_gen", "core.ssh.draft", "core.workable_daily"):
                try:
                    importlib.import_module(m)
                except Exception as e:                  # gagal impor muncul lagi (dengan pesan jelas) saat dipakai
                    log.debug("pemanasan impor %s gagal: %s", m, e)
        threading.Thread(target=work, name="prewarm", daemon=True).start()

    # ── ingat keadaan & periksa awal ─────────────────────────────────────
    def _ui_vars(self) -> dict:
        """Isian yang diketik ulang tiap sesi kalau tidak diingat."""
        v = {"tql_sites": self.tql_sites, "prs_preset": self.prs_preset, "qc_area": self.qc_area, "wl_hari": self.wl_hari,
             "wl_partner": self.wl_partner, "m_tower": self.m_tower, "prs_ip": self.prs_ip,
             "rev_peninjau": self.rev["peninjau"]}
        v.update({f"ssh_{k}": x for k, x in self.ssh.items()})
        v.update({f"wd_{k}": x for k, x in self.wd.items() if k != "tanggal"})
        if hasattr(self, "rq"):                          # Request: rentang tanggal tidak diingat (selalu 7 hari terakhir)
            v.update({f"rq_{k}": self.rq[k] for k in ("grain", "level", "peminta")})
            v["rq_preset"] = self.rq_preset
        return v

    def _save_ui(self):
        try:
            self.s["ui"] = {"geometry": self.geometry(), "tab": self.bar.current,
                            **{k: x.get() for k, x in self._ui_vars().items()}}
            save_settings(self.s)
        except (AttributeError, OSError, tk.TclError):
            pass

    def _restore_ui(self):
        try:
            self._restore_ui_()
        except AttributeError:                   # tab yang gagal dibangun tidak punya variabelnya
            pass

    def _restore_ui_(self):
        u = self.s.get("ui") or {}
        if u.get("geometry"):
            try:
                self.geometry(u["geometry"])
            except tk.TclError:
                pass
        for k, x in self._ui_vars().items():
            if u.get(k) not in (None, ""):
                x.set(u[k])
        if hasattr(self, "prs_preset"):              # nama preset lama/terhapus → nama sekarang atau default
            from core.prs import presets as P
            got = self.prs_preset.get()
            c = P.canonical(got)
            if c is None:
                log.warning("preset XML PRS tersimpan '%s' tidak dikenal lagi — memakai '%s'", got, P.DEFAULT)
            if c != got:
                self.prs_preset.set(c or P.DEFAULT)
        if u.get("tql_sites") and hasattr(self, "tarik_txt"):
            self.tarik_txt.delete("1.0", "end")
            self.tarik_txt.insert("1.0", "\n".join(u["tql_sites"].split()))
        if u.get("tab") in self.frames:
            self.bar.select(u["tab"])

    def _on_close(self):
        self._save_ui()
        self.destroy()

    def destroy(self):
        # batalkan after() yang tertunda (_drain, poll job, pantau Tracker) supaya tidak ada
        # "invalid command name …" di konsol saat jendela ditutup
        try:
            for a in self.tk.splitlist(self.tk.call("after", "info")):
                self.tk.call("after", "cancel", a)
        except tk.TclError:
            pass
        super().destroy()

    def _preflight(self):
        """Path di Pengaturan yang sudah tidak ada (dipindah/dihapus) dilaporkan sekarang, bukan saat job gagal."""
        hilang = [f"{k} → {v}" for k, v in self.s.items()
                  if isinstance(v, str) and v and k not in ("ui",) and ("/" in v or "\\" in v)
                  and k not in ("archive", "archive_prs", "tracker_store", "insight_store", "library", "wholenet",
                                "harian_out", "siteref_dir", "prs_result", "inbox_dir", "kpi_archive", "raw_dir")
                  and not Path(v).exists()]
        for h in hilang:
            log.warning("Pengaturan menunjuk berkas yang tidak ada: %s — pilih ulang", h)

    # ── kerangka ─────────────────────────────────────────────────────────
    def _build(self):
        S.apply(self)
        top = tk.Frame(self, bg=S.PANEL)
        top.pack(fill="x")
        tk.Label(top, text="RNO Workbench", bg=S.PANEL, fg=S.INK, font=S.F["title"]).pack(side="left", padx=(18, 14), pady=9)
        self.lbl_ver = tk.Label(top, text="", bg=S.PANEL, fg=S.SUB, font=S.F["mono"])
        self.lbl_ver.pack(side="left")
        right = tk.Frame(top, bg=S.PANEL)
        right.pack(side="right", padx=18)
        self.dot = tk.Canvas(right, width=10, height=10, bg=S.PANEL, highlightthickness=0)
        self.dot.create_oval(1, 1, 9, 9, fill=S.SUB, outline="", tags="d")
        self.dot.pack(side="left", padx=(0, 8))
        self.lbl_trk = tk.Label(right, text="Tracker belum dimuat", bg=S.PANEL, fg=S.SUB, font=S.F["small"])
        self.lbl_trk.pack(side="left")
        tk.Frame(self, bg=S.LINE, height=1).pack(fill="x")
        holder = tk.Frame(self, bg=S.PANEL)
        holder.pack(fill="x")
        self.bar = S.TabBar(holder, self._show_tab)
        self.bar.pack(side="left")

        pw = tk.PanedWindow(self, orient="vertical", bg=S.BG, sashwidth=5, bd=0)
        pw.pack(fill="both", expand=True)
        self.stack = tk.Frame(pw, bg=S.BG)
        pw.add(self.stack, stretch="always")
        logf = tk.Frame(pw, bg=S.LOG_BG)
        pw.add(logf, height=180, stretch="never")
        head = tk.Frame(logf, bg=S.LOG_BG)
        head.pack(fill="x")
        tk.Label(head, text="Log", bg=S.LOG_BG, fg="#C9D1DA", font=S.F["h2"]).pack(side="left", padx=(18, 10), pady=5)
        tk.Label(head, text="semua pekerjaan, tidak bisa disembunyikan", bg=S.LOG_BG, fg=S.LOG_DIM,
                 font=S.F["small"]).pack(side="left")
        ttk.Button(head, text="Salin", style="Log.TButton", command=self._copy_log).pack(side="right", padx=(4, 18))
        ttk.Button(head, text="Buka folder state", style="Log.TButton",
                   command=lambda: self._open_path(STATE)).pack(side="right")
        tk.Frame(logf, bg=S.LOG_LINE, height=1).pack(fill="x")
        self.txt = tk.Text(logf, height=9, font=S.F["mono"], bg=S.LOG_BG, fg=S.LOG_FG, wrap="none",
                           state="disabled", bd=0, padx=18, pady=6, insertbackground=S.LOG_FG)
        self.txt.tag_configure("INFO", foreground=S.LOG_FG)
        self.txt.tag_configure("WARNING", foreground=S.LOG_WARN)
        self.txt.tag_configure("ERROR", foreground=S.LOG_ERR)
        self.txt.pack(fill="both", expand=True)
        tk.Frame(self, bg=S.LINE, height=1).pack(fill="x")
        sb = tk.Frame(self, bg=S.PANEL)
        sb.pack(fill="x")
        self.btn_cancel = ttk.Button(sb, text="Batal", command=self._cancel_job, state="disabled")
        self.btn_cancel.pack(side="right", padx=(4, 14), pady=1)
        self.pbar = ttk.Progressbar(sb, length=220, mode="determinate")
        self.pbar.pack(side="right", pady=3)
        self.status = tk.Label(sb, text="", anchor="w", bg=S.PANEL, fg=S.SUB, font=S.F["small"], padx=18, pady=3)
        self.status.pack(side="left", fill="x", expand=True)
        self._jobs: dict = {}

        self.frames = {}
        for name, fn in [("Tracker", self._tab_tracker), ("Siteref", self._tab_siteref),
                         ("Tarik", self._tab_tarik), ("Data", self._tab_data), ("Harian", self._tab_harian),
                         ("KPI", self._tab_kpi), ("Workable", self._tab_workable), ("SSH", self._tab_ssh),
                         ("Request", self._tab_request), ("Pengaturan", self._tab_settings)]:
            f = tk.Frame(self.stack, bg=S.BG, padx=18, pady=14)
            f.place(relx=0, rely=0, relwidth=1, relheight=1)
            self.frames[name] = f
            self.bar.add(name)
            try:
                fn(f)
            except Exception as e:  # noqa: BLE001 — satu tab rusak tidak boleh mematikan jendela
                ttk.Label(f, text=f"Tab gagal dibangun: {e}").pack()
                log.exception("tab %s", name)
        self.nb = _Tabs(self.bar, self.frames)
        self.bar.select("Tracker")
        self._refresh_versions()

    def _show_tab(self, name):
        self.frames[name].tkraise()

    def _open_path(self, p):
        try:
            os.startfile(str(p))  # type: ignore[attr-defined]  # Windows
        except AttributeError:
            log.info("folder: %s", p)

    def _busy_dot(self, on: bool):
        self.dot.itemconfigure("d", fill=S.WARN if on else S.OK)

    def _refresh_versions(self):
        c = getattr(self, "sr_cells", None)
        sr = (f"F3 {len(c):,} cell" if c is not None else
              Path(self.s["siteref_cache"]).name if self.s["siteref_cache"] else "-")
        ran = "-"
        if self.s["ran5g"]:
            from core.inbox import _date_from_name
            d = _date_from_name(Path(self.s["ran5g"]).name)
            ran = f"{d} ({(datetime.now() - datetime.strptime(d, '%Y-%m-%d')).days} hari)" if d else Path(self.s["ran5g"]).name[:22]
        self.lbl_ver.configure(text=f"app {APP_VERSION} · skema 21 field · siteref {sr} · RAN 5G {ran}")

    def _drain(self):
        try:
            while True:
                kind, *rest = self.q.get_nowait()
                if kind == "log":
                    lvl, msg = rest
                    self.txt.configure(state="normal")
                    self.txt.insert("end", msg + "\n", lvl)
                    self.txt.see("end")
                    self.txt.configure(state="disabled")
                elif kind == "call":
                    fn, args = rest
                    fn(*args)
        except queue.Empty:
            pass
        self.after(100, self._drain)

    def ui(self, fn, *args):
        self.q.put(("call", fn, args))

    def _copy_log(self):
        self.clipboard_clear()
        self.clipboard_append(self.txt.get("1.0", "end"))

    def job(self, name, fn, done=None):
        """Jalankan fn di thread; print() modul lama masuk log; done(hasil) di thread UI.
        fn boleh menerima (p) atau (p, c): p = Progress (total/step → bilah progres + item di status),
        c = Event batal (tombol Batal aktif hanya untuk job yang memeriksanya)."""
        import inspect
        if self.busy.get(name):
            log.warning("%s masih berjalan — tunggu selesai atau tekan Batal", name)
            return
        nparam = len(inspect.signature(fn).parameters)

        def wrapped(p, c):
            with contextlib.redirect_stdout(_Stdout()):
                return fn(*(p, c)[:nparam])
        self.busy[name] = True
        self._busy_dot(True)
        self._save_ui()
        prog = Progress(label=name)
        prog.subscribe(lambda p: self.ui(self._show_progress, name, p.done, p.total, p.item))
        j = run_job(wrapped, prog, name=name)
        self._jobs[name] = (j, nparam >= 2)
        self._show_progress(name, 0, 0, "")

        def poll():
            if not j.finished:
                self.after(200, poll)
                return
            self.busy[name] = False
            self._jobs.pop(name, None)
            self._busy_dot(any(self.busy.values()))
            self._show_progress(None, 0, 0, "")
            dur = f"{j.progress.elapsed:.1f} s"
            self.status.configure(text=(f"selesai: {name} · {dur} · {datetime.now():%H:%M:%S}" if j.error is None
                                        else f"{'dibatalkan' if isinstance(j.error, runtime.Dibatalkan) else 'gagal'}: "
                                             f"{name} — lihat log"))
            if j.error is None and done:
                done(j.result())
        self.after(200, poll)

    def _show_progress(self, name, done, total, item):
        """Satu bilah untuk job terakhir yang masih berjalan; tak tentu bila total belum diketahui."""
        if name is None:
            if self._jobs:                       # masih ada job lain → tampilkan yang terakhir
                n = list(self._jobs)[-1]
                p = self._jobs[n][0].progress
                return self._show_progress(n, p.done, p.total, p.item)
            self.pbar.stop()
            self.pbar.configure(mode="determinate", value=0)
            self.btn_cancel.configure(state="disabled")
            return
        if total:
            self.pbar.stop()
            self.pbar.configure(mode="determinate", maximum=total, value=done)
            txt = f"berjalan: {name} · {done}/{total}" + (f" · {item}" if item else "")
        else:
            if str(self.pbar.cget("mode")) != "indeterminate":
                self.pbar.configure(mode="indeterminate")
                self.pbar.start(12)
            txt = f"berjalan: {name}" + (f" · {item}" if item else "")
        others = [n for n in self._jobs if n != name]
        self.status.configure(text=txt + (f"   (juga berjalan: {', '.join(others)})" if others else ""))
        self.btn_cancel.configure(state="normal" if self._jobs.get(name, (None, False))[1] else "disabled")

    def _cancel_job(self):
        if self._jobs:
            n = list(self._jobs)[-1]
            j, ok = self._jobs[n]
            if ok:
                j.cancel()
                log.warning("[%s] batal diminta — berhenti setelah langkah yang sedang berjalan", n)
                self.btn_cancel.configure(state="disabled")

    def pick(self, key, dir_=False, types=None):
        p = filedialog.askdirectory() if dir_ else filedialog.askopenfilename(filetypes=types or [("Semua", "*.*")])
        if p:
            self.s[key] = p
            save_settings(self.s)
            self._refresh_versions()
            if key == "siteref_cache":
                self._cache_check(p)
        return p

    def _cache_check(self, p):
        """Periksa berkas 'Siteref cache' saat dipilih: jenis dari isi, jumlah MOEntity/tower/cluster."""
        from core import siteref_cache as SC

        def work():
            jenis = SC.sniff(p)
            c = SC.load(p)
            towers = {r.get("tower") for r in c["lookup"].values() if isinstance(r, dict) and r.get("tower")}
            log.info("siteref cache %s: jenis %s · %s MOEntity · %s tower · %s cluster%s", Path(p).name, jenis,
                     f"{len(c['lookup']):,}", f"{len(towers):,}", f"{len(c['clusters']):,}",
                     "" if jenis == "json" else " — dikonversi ke JSON di state/ saat dipakai app lama")
        self.job("cek cache", work)

    def _cache_from_f3(self, cells, towers=None) -> Path:
        """Cache bentuk app lama dari siteref F3. Untuk TQL hanya tower yang diminta (ribuan cell, bukan
        ~1 juta): membangun JSON sejuta cell menahan GIL beberapa detik dan membekukan jendela."""
        from core import siteref_cache as SC
        if towers:
            sub = cells[cells["tower"].isin(set(towers))]
            log.info("memakai siteref F3: %s cell untuk %d tower", f"{len(sub):,}", len(set(towers)))
            return SC.write(SC.from_cells(sub), STATE / "siteref_cache_tql.json")
        dst = STATE / "siteref_cache_dari_F3.json"
        src = Path(self.s["siteref_dir"]) / "cells.parquet"
        if not dst.exists() or (src.exists() and dst.stat().st_mtime < src.stat().st_mtime):
            SC.write(SC.from_cells(cells), dst)
        log.info("memakai siteref F3 (%s cell, termasuk W36 bila sudah dipilih)", f"{len(cells):,}")
        return dst

    def _cache_json(self, s, cells=None, prefer_f3=False, towers=None) -> Path | None:
        """Cache bentuk app lama (TQL, Harian). Urutan:
        TQL  (prefer_f3+towers): potongan siteref F3 untuk tower yang diminta → Siteref cache → None
        Harian: cache dari siteref F3 (dibuat saat Bangun siteref) → Siteref cache (dikonversi bila perlu)
                → siteref F3 dikonversi sekarang (proses terpisah) → None"""
        from core import siteref_cache as SC
        if prefer_f3 and towers and cells is not None and len(cells) and cells["tower"].isin(set(towers)).any():
            return self._cache_from_f3(cells, towers)
        if not towers:
            j = SC.f3_json(STATE, self.s["siteref_dir"])
            if j:
                log.info("memakai siteref F3 (tab Siteref) → %s", j.name)
                return j
        if s.get("siteref_cache"):
            out = SC.ensure_json(s["siteref_cache"], STATE)
            log.info("memakai Siteref cache %s%s", Path(s["siteref_cache"]).name,
                     "" if out == Path(s["siteref_cache"]) else f" (dikonversi → {out.name})")
            return out
        if cells is not None and len(cells):
            return SC.build_f3_json_isolated(STATE, self.s["siteref_dir"])
        return None

    # ── Tracker ─────────────────────────────────────────────────────────
    def _tab_tracker(self, f):
        row = tk.Frame(f, bg=S.BG)
        row.pack(fill="x", pady=(0, 10))
        ttk.Button(row, text="Muat Master Tracker…", style="Primary.TButton", command=self._tracker_pick).pack(side="left")
        ttk.Button(row, text="Folder pantau…", command=lambda: self.pick("tracker_watch", True)).pack(side="left", padx=6)
        ttk.Label(row, text="Cari cluster").pack(side="left", padx=(16, 6))
        self.trk_q = tk.StringVar()
        self.trk_q.trace_add("write", lambda *a: self._tracker_fill_later())
        ttk.Entry(row, textvariable=self.trk_q, width=26).pack(side="left")
        self.trk_stat = ttk.Label(row, text="", style="Sub.TLabel")
        self.trk_stat.pack(side="right")
        stats = tk.Frame(f, bg=S.BG)
        stats.pack(fill="x", pady=(0, 10))
        self.stat = {}
        for i, (k, lbl, col) in enumerate([("site", "Site ZMG", S.INK), ("Done", "Done", S.OK),
                                           ("Locked", "Locked", S.INK), ("Pending", "Pending", S.WARN),
                                           ("NY Locked", "NY Locked", S.INK), ("Take Out", "Take Out", S.INK),
                                           ("Reactivated", "Reactivated", S.INK)]):
            st = S.Stat(stats, lbl, col)
            st.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            stats.grid_columnconfigure(i, weight=1, uniform="s")
            self.stat[k] = st
        body = tk.Frame(f, bg=S.BG)
        body.pack(fill="both", expand=True)
        c1 = S.Card(body, "Cluster ZMG — Master Tracker")
        c1.pack(side="left", fill="both", expand=True)
        a, self.tv_cl = tree(c1.body, ("cluster", "zona", "site", "done", "locked", "pending", "ny_locked", "mocn_terakhir"),
                             {"cluster": 290, "zona": 65, "site": 50, "done": 55, "locked": 65, "pending": 70,
                              "ny_locked": 80, "mocn_terakhir": 115})
        a.pack(fill="both", expand=True)
        c2 = S.Card(body, "Berubah sejak snapshot sebelumnya")
        c2.pack(side="left", fill="both", padx=(10, 0))
        b, self.tv_diff = tree(c2.body, ("site", "kolom", "lama", "baru"), {"site": 140, "kolom": 170, "lama": 110, "baru": 110})
        b.pack(fill="both", expand=True)

    def _tracker_pick(self):
        p = filedialog.askopenfilename(filetypes=[("Master Tracker", "*.xlsx")])
        if p:
            self._tracker_load(Path(p))

    def _tracker_load(self, path: Path):
        from core import inbox, tracker_snapshot as T
        store = Path(self.s["tracker_store"])

        def work():
            det = inbox.detect(path)
            if det.jenis != "MASTER_TRACKER":
                raise runtime.KontrakRusak(f"{path.name} bukan Master Tracker ({det.jenis})")
            t0 = time.monotonic()
            snap = T.read_master_isolated(path, STATE / "tmp")
            tanggal = det.tanggal or datetime.now().strftime("%Y-%m-%d")
            prev = [p for p in T.snapshots(store) if p.stem != f"tracker_{tanggal}"]
            T.save(snap, store, tanggal)
            d = T.diff(__import__("pandas").read_parquet(prev[-1]), snap) if prev else None
            log.info("Tracker %s: %d site, dibaca %.1f s, header bertanggal %s", tanggal, len(snap),
                     time.monotonic() - t0, snap.attrs.get("dated", {}))
            if d is not None:
                log.info("diff vs %s: %s", prev[-1].stem[8:], d.ringkas())
            else:
                log.info("diff: belum ada snapshot sebelumnya")
            return snap, tanggal, d, path.stat().st_mtime
        self.job("tracker", work, self._tracker_done)

    def _tracker_done(self, res):
        from core import tracker_snapshot as T
        self.tracker_snap, tanggal, d, self.tracker_loaded_mtime = res
        sm = T.summary(self.tracker_snap)
        st = sm["status"]
        n = sm["site"] or 1
        self.stat["site"].set(f"{sm['site']:,}".replace(",", "."), f"{sm['cluster']} cluster")
        for k in ("Done", "Locked", "Pending", "NY Locked", "Take Out", "Reactivated"):
            v = st.get(k, 0)
            sub = f"{v / n * 100:.0f}%" if k == "Done" else (f"{sm['pending_tanpa_plan']} tanpa Plan Date" if k == "Pending" else "")
            self.stat[k].set(f"{v:,}".replace(",", "."), sub)
        self.trk_stat.configure(text=f"snapshot {tanggal}")
        self.lbl_trk.configure(text=f"Tracker {tanggal} · dimuat {datetime.now():%H:%M} · pantau folder tiap 10 menit")
        self._busy_dot(False)
        self._tracker_fill()
        fill(self.tv_diff, d.berubah.head(500).itertuples(index=False) if d is not None else [])

    def _tracker_fill_later(self):
        """Saring tabel cluster 250 ms setelah ketikan terakhir, bukan tiap huruf."""
        if getattr(self, "_trk_after", None):
            self.after_cancel(self._trk_after)
        self._trk_after = self.after(250, self._tracker_fill)

    def _load_tracker_saved(self):
        """Snapshot Tracker terakhir (state/tracker) dimuat di latar saat start: worklist SSH, QC, MOCN
        langsung bisa dipakai tanpa memuat ulang Master Tracker 34 MB."""
        store = Path(self.s["tracker_store"])
        if not store.exists():
            return

        def work():                                      # impor tracker_snapshot (pandas) di thread kerja, bukan saat start
            import pandas as pd
            from core import tracker_snapshot as T
            snaps = T.snapshots(store)
            if not snaps:
                return None
            last = snaps[-1]
            return pd.read_parquet(last), last.stem.replace("tracker_", ""), None, last.stat().st_mtime
        self.after(80, lambda: self.job("muat tracker", work, lambda r: r and self._tracker_done(r)))

    def _tracker_fill(self):
        self._trk_after = None
        if self.tracker_snap is None:
            return
        from core import tracker_snapshot as T
        if getattr(self, "_trk_pc_src", None) is not self.tracker_snap:
            self._trk_pc, self._trk_pc_src = T.per_cluster(self.tracker_snap), self.tracker_snap
        pc = self._trk_pc.copy()
        q = self.trk_q.get().lower()
        if q:
            pc = pc[pc["cluster"].str.lower().str.contains(q, regex=False)]
        pc["mocn_terakhir"] = pc["mocn_terakhir"].dt.strftime("%Y-%m-%d")
        fill(self.tv_cl, pc.itertuples(index=False))

    def _watch_tracker(self):
        """Pantau folder: Master Tracker yang lebih baru dimuat di latar, tabel tidak terkunci."""
        d = self.s.get("tracker_watch")
        if d and Path(d).is_dir() and not self.busy.get("tracker"):
            # nama asli "00. Master Tracker MOCN … 9-Oct-26 @7AM.xlsx" (spasi) — dulu hanya "*Master_Tracker*" → tak pernah cocok
            cand = sorted((p for p in Path(d).glob("*.xlsx") if re.search(r"master[ _-]*tracker", p.name, re.I)),
                          key=lambda p: p.stat().st_mtime)
            if cand and cand[-1].stat().st_mtime > self.tracker_loaded_mtime:
                log.info("Tracker baru di folder pantau: %s", cand[-1].name)
                self._tracker_load(cand[-1])
        self.after(10 * 60 * 1000, self._watch_tracker)

    # ── Siteref ─────────────────────────────────────────────────────────
    def _tab_siteref(self, f):
        row = tk.Frame(f, bg=S.BG)
        row.pack(fill="x", pady=(0, 10))
        for k, t in [("w36", "W36…"), ("siteref_cache", "Siteref cache…"), ("ran5g", "RAN 5G…"),
                     ("hygiene", "Hygiene REF…"), ("rinjani", "Rinjani…")]:
            ttk.Button(row, text=t, command=lambda k=k: self.pick(k)).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Bangun siteref", style="Primary.TButton", command=self._siteref_build).pack(side="left", padx=(10, 6))
        ttk.Label(row, text="QC area").pack(side="left", padx=(10, 4))
        self.qc_area = tk.StringVar(value="Karawang")
        ttk.Entry(row, textvariable=self.qc_area, width=16).pack(side="left")
        ttk.Button(row, text="QC", command=self._siteref_qc).pack(side="left", padx=6)
        ttk.Button(row, text="Cek relasi sumber", command=self._relasi).pack(side="left")
        stats = tk.Frame(f, bg=S.BG)
        stats.pack(fill="x", pady=(0, 10))
        self.sr_stat = {}
        for i, (k, lbl) in enumerate([("cell", "Cell"), ("tower", "Tower"), ("4G", "Cell 4G"), ("5G", "Cell 5G"),
                                      ("2G", "Cell 2G"), ("cluster", "Cluster")]):
            st = S.Stat(stats, lbl)
            st.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            stats.grid_columnconfigure(i, weight=1, uniform="s")
            self.sr_stat[k] = st
        body = tk.Frame(f, bg=S.BG)
        body.pack(fill="both", expand=True)
        c1 = S.Card(body, "QC siteref terhadap Tracker")
        c1.pack(side="left", fill="both", expand=True)
        a, self.tv_qc = tree(c1.body, ("cek", "status", "detail"), {"cek": 330, "status": 90, "detail": 560}, 12)
        a.pack(fill="both", expand=True)
        c2 = S.Card(body, "Relasi antar sumber")
        c2.pack(side="left", fill="both", expand=True, padx=(10, 0))
        b, self.tv_rel = tree(c2.body, ("relasi", "n", "cocok", "persen", "contoh_tidak_cocok", "catatan"),
                              {"relasi": 230, "n": 60, "cocok": 60, "persen": 60, "contoh_tidak_cocok": 260, "catatan": 160}, 12)
        b.pack(fill="both", expand=True)
        self.sr_cells = self.sr_sites = None
        self._load_siteref_saved()

    def _load_siteref_saved(self):
        """Siteref terakhir dimuat di latar saat start — jendela tidak menunggu parquet besar."""
        d = Path(self.s["siteref_dir"])
        if not (d / "cells.parquet").exists():
            return

        def work():
            import pandas as pd
            return pd.read_parquet(d / "cells.parquet"), pd.read_parquet(d / "sites.parquet")

        def fin(r):
            self.sr_cells, self.sr_sites = r
            self._siteref_stats()
            log.info("siteref tersimpan dimuat: %s cell, %s tower", f"{len(self.sr_cells):,}", f"{len(self.sr_sites):,}")
        self.after(50, lambda: self.job("muat siteref", work, fin))

    def _siteref_stats(self):
        self._refresh_versions()
        self._siteref_stats_()

    def _siteref_stats_(self):
        c, s = self.sr_cells, self.sr_sites
        f = lambda v: f"{v:,}".replace(",", ".")
        self.sr_stat["cell"].set(f(len(c)), ", ".join(f"{k} {f(v)}" for k, v in c["src"].value_counts().head(3).items()))
        self.sr_stat["tower"].set(f(len(s)))
        for k in ("4G", "5G", "2G"):
            self.sr_stat[k].set(f(int((c["tech"] == k).sum())))
        self.sr_stat["cluster"].set(f(int(s["cluster"].nunique())), f"asal: {s['cluster_src'].value_counts().to_dict()}")

    def _siteref_build(self):
        import pandas as pd
        from core import siteref_model as SM
        s, snap = dict(self.s), self.tracker_snap

        def work(p):
            layers, lewat = [], []
            p.total = 3 + sum(1 for k in ("w36", "siteref_cache", "ran5g", "hygiene", "rinjani") if s.get(k))

            def lapis(nama, fn):
                """Satu sumber gagal tidak menggagalkan siteref: dicatat, sumber lain tetap dipakai."""
                p.step(item=f"baca {nama}")
                try:
                    df = fn()
                except (runtime.KontrakRusak, ValueError, KeyError, OSError) as e:
                    log.warning("%s dilewati: %s", nama, e)
                    lewat.append(nama)
                    return None
                layers.append(df)
                return df

            if s.get("w36"):
                d = lapis("W36", lambda: SM.read_w36(s["w36"]))
                if d is not None:
                    log.info("W36: %d cell", len(d))
            else:
                log.warning("W36 belum dipilih — siteref memakai cache sebagai lapis 4G/2G")
            if s.get("siteref_cache"):
                d = lapis("Siteref cache", lambda: SM.cells_from_cache(s["siteref_cache"]))
                if d is not None:
                    log.info("cache: %d cell", len(d))
            if s.get("ran5g"):
                d = lapis("RAN 5G", lambda: SM.cells_from_ran5g(s["ran5g"]))
                if d is not None:
                    log.info("RAN 5G (%s): %d cell", d.attrs.get("tanggal", ""), len(d))
            if s.get("hygiene"):
                d = lapis("Hygiene REF", lambda: SM.cells_from_hygiene_ref(s["hygiene"]))
                if d is not None:
                    log.info("Hygiene REF: %d cell site baru", len(d))
            if not layers:
                raise runtime.DataTidakAda("tidak ada sumber cell yang terbaca (W36 / cache / RAN 5G)"
                                           + (f" — dilewati: {', '.join(lewat)}" if lewat else ""))
            lapis_d = {l["src"].iloc[0].split(" ›")[0]: l for l in layers if len(l)}
            cells = SM.build_cells(*layers)
            rj = None
            if s.get("rinjani"):
                from core.prs.xml_builder import _rinjani_rows
                p.step(item="baca Rinjani")
                try:
                    rj = pd.DataFrame(_rinjani_rows(Path(s["rinjani"]))[0])
                    log.info("Rinjani: %d baris", len(rj))
                except (ValueError, KeyError, OSError) as e:
                    log.warning("Rinjani dilewati: %s", e)
                    lewat.append("Rinjani")
            if snap is None:
                log.warning("Tracker belum dimuat — MOCN, Keep/Drop, pasangan tidak ikut")
            p.step(item="gabung cell → tower")
            sites = SM.build_sites(cells, rj, snap)
            cells = SM.finalize(cells, sites)
            p.step(item="simpan")
            pc, ps = SM.save(cells, sites, s["siteref_dir"])
            p.step(item="cache untuk Harian/TQL (proses terpisah)")
            from core import siteref_cache as SC
            try:
                j = SC.build_f3_json_isolated(STATE, s["siteref_dir"])
                log.info("cache app lama dari siteref F3 → %s (dipakai tab Harian)", j.name)
            except runtime.KontrakRusak as e:
                log.warning("%s — Harian tetap memakai Siteref cache", e)
            log.info("siteref → %s (%d cell) · %s (%d tower)%s", pc.name, len(cells), ps.name, len(sites),
                     f" · DILEWATI: {', '.join(lewat)}" if lewat else "")
            return cells, sites, lapis_d
        def fin(r):
            self.sr_cells, self.sr_sites, self.sr_lapis = r
            self._siteref_stats()
            self._siteref_qc()
        self.job("siteref", work, fin)

    def _siteref_qc(self):
        from core import siteref_model as SM
        if self.sr_cells is None:
            log.warning("bangun siteref dulu")
            return
        area, snap, c, st = self.qc_area.get().strip() or None, self.tracker_snap, self.sr_cells, self.sr_sites
        lapis = getattr(self, "sr_lapis", None)

        def work():
            q = SM.qc(c, st, area, tracker=snap, lapis=lapis)
            for r in q.itertuples(index=False):
                (log.warning if r.status == "GAGAL" else log.info)("QC %s: %s — %s", area or "semua", r.cek, r.status)
            return q
        self.job("qc", work, lambda q: fill(self.tv_qc, q.itertuples(index=False)))

    def _relasi(self):
        import pandas as pd
        from core import relations
        s = dict(self.s)
        snap = self.tracker_snap

        def work():
            src = {}
            if snap is not None:
                src["tracker"] = snap
            def ambil(nama, fn):
                try:
                    src[nama] = fn()
                except (runtime.KontrakRusak, ValueError, KeyError, OSError) as e:
                    log.warning("relasi: %s dilewati — %s", nama, e)

            def rinjani():
                from core.prs.xml_builder import _rinjani_rows
                return pd.DataFrame(_rinjani_rows(Path(s["rinjani"]))[0])

            def cache():
                from core import siteref_cache as SC
                c = SC.load(s["siteref_cache"])
                ca = pd.DataFrame.from_dict(c["lookup"], orient="index")
                ca["cluster"] = pd.Series(c["mo_to_cluster"])
                return ca

            def ran5g():
                from python_calamine import CalamineWorkbook
                r = CalamineWorkbook.from_path(s["ran5g"]).get_sheet_by_name("RAN 5G").to_python()
                return pd.DataFrame(r[1:], columns=r[0])
            for k, fn in (("rinjani", rinjani), ("siteref_cache", cache), ("ran5g", ran5g)):
                if s[k]:
                    ambil({"siteref_cache": "cache"}.get(k, k), fn)
            if not src:
                raise runtime.DataTidakAda("belum ada sumber: muat Tracker / Rinjani / siteref / RAN 5G")
            log.info("cek relasi: %s", ", ".join(src))
            return relations.cek(src)
        self.job("relasi", work, lambda df: fill(self.tv_rel, df.itertuples(index=False)))

    # ── Tarik ───────────────────────────────────────────────────────────
    def _tab_tarik(self, f):
        """Satu daftar site untuk dua keluaran: TQL PMOWS dan XML PRS (preset). Pustaka/KPI manual
        tetap ada, tapi di jendela 'Lanjutan' supaya tab utama tidak penuh."""
        top = tk.Frame(f, bg=S.BG)
        top.pack(fill="x")
        c = S.Card(top, "Site / cluster — satu per baris, atau dipisah spasi/koma")
        c.pack(side="left", fill="both")
        self.tarik_txt = tk.Text(c.body, width=34, height=14, font=S.F["mono"], bd=0, padx=8, pady=6,
                                 highlightthickness=1, highlightbackground=S.LINE)
        self.tarik_txt.pack(fill="both", expand=True, padx=10, pady=(8, 4))
        self.tarik_n = tk.Label(c.body, text="0 entri", bg=S.PANEL, fg=S.SUB, font=S.F["small"], anchor="w")
        self.tarik_n.pack(fill="x", padx=10, pady=(0, 4))
        bp = tk.Frame(c.body, bg=S.PANEL)
        bp.pack(fill="x", padx=10, pady=(0, 8))
        ttk.Button(bp, text="Dari Submission Plan", command=self._plan_ke_tarik).pack(side="left")
        # F7-7: default satu berkas (kolom Cluster bila ada); dipakai bersama tab Workable (hygiene mentah)
        self.tarik_per_cluster = tk.BooleanVar(value=self.s.get("keluaran_per_cluster", "0") == "1")
        self.tarik_per_cluster.trace_add("write", lambda *a: self.s.__setitem__(
            "keluaran_per_cluster", "1" if self.tarik_per_cluster.get() else "0"))
        ttk.Checkbutton(bp, text="pecah per cluster (1 berkas/cluster)", variable=self.tarik_per_cluster).pack(side="left", padx=8)
        self.tarik_txt.bind("<<Modified>>", self._tarik_count)
        self.tql_sites = tk.StringVar(value="")          # disimpan/diingat; disinkronkan dengan kotak teks
        right = tk.Frame(top, bg=S.BG)
        right.pack(side="left", fill="both", expand=True, padx=(10, 0))
        c1 = S.Card(right, "TQL PMOWS — dipecah per 64 kriteria")
        c1.pack(fill="x")
        r1 = tk.Frame(c1.body, bg=S.PANEL, padx=12, pady=10)
        r1.pack(fill="x")
        ttk.Button(r1, text="Buat TQL", style="Primary.TButton", command=self._tql).pack(side="left")
        self.tql_info = ttk.Label(r1, text="", style="PanelSub.TLabel")
        self.tql_info.pack(side="left", padx=12)
        from core.prs import presets as P
        c2 = S.Card(right, "XML PRS — template jadi, objek = cell site di atas, dipisah per IP (whole-network)")
        c2.pack(fill="x", pady=(10, 0))
        r2 = tk.Frame(c2.body, bg=S.PANEL, padx=12, pady=10)
        r2.pack(fill="x")
        self.prs_preset = tk.StringVar(value=P.DEFAULT)
        ttk.Label(r2, text="Preset", style="PanelSub.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Combobox(r2, textvariable=self.prs_preset, values=list(P.PRESETS), width=52,
                     state="readonly").grid(row=0, column=1, columnspan=3, sticky="w", padx=6)
        kemarin = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
        self.prs_begin = tk.StringVar(value=f"{kemarin} 00:00")
        self.prs_end = tk.StringVar(value=f"{kemarin} 23:59")
        ttk.Label(r2, text="Mulai", style="PanelSub.TLabel").grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Entry(r2, textvariable=self.prs_begin, width=17, font=S.F["mono"]).grid(row=1, column=1, sticky="w", padx=6, pady=(6, 0))
        ttk.Label(r2, text="Selesai", style="PanelSub.TLabel").grid(row=1, column=2, sticky="w", pady=(6, 0))
        ttk.Entry(r2, textvariable=self.prs_end, width=17, font=S.F["mono"]).grid(row=1, column=3, sticky="w", padx=6, pady=(6, 0))
        b2 = tk.Frame(r2, bg=S.PANEL)
        b2.grid(row=2, column=1, columnspan=3, sticky="w", padx=6, pady=(8, 0))
        ttk.Button(b2, text="Buat XML PRS", style="Primary.TButton", command=self._prs_cepat).pack(side="left")
        ttk.Button(b2, text="Whole-network…", command=self._wholenet_pick).pack(side="left", padx=6)
        ttk.Button(b2, text="Lanjutan (pustaka/KPI manual)…", command=self._prs_lanjutan).pack(side="left")
        ttk.Button(b2, text="Template terjadwal", command=self._prs_terjadwal).pack(side="left", padx=6)
        ttk.Button(b2, text="+ terpisah (lama)", command=lambda: self._prs_terjadwal(terpisah=True)).pack(side="left")
        self.prs_info = tk.Label(c2.body, text="", bg=S.PANEL, fg=S.SUB, font=S.F["small"], anchor="w", justify="left")
        self.prs_info.pack(fill="x", padx=12, pady=(0, 8))
        self.prs_info.bind("<Configure>", lambda e: self.prs_info.configure(wraplength=max(200, e.width - 8)))
        self._prs_info_update()
        # pilihan disimpan saat diganti; tidak selama _restore_ui (settings bisa tersimpan setengah pulih)
        self.prs_preset.trace_add("write", lambda *a: (self._prs_info_update(),
                                                       getattr(self, "_ui_ready", False) and self._save_ui()))
        self._wn_cache: dict = {}
        self._prs_win = None
        ct = card(f, "Hasil TQL — salin per blok ke PMOWS (maks 64 kriteria per query)", pady=(10, 0))
        hb = tk.Frame(ct.body, bg=S.PANEL)
        hb.pack(fill="x", padx=10, pady=(6, 0))
        ttk.Button(hb, text="Salin semua", command=lambda: self._clip(self.tql_txt.get("1.0", "end"))).pack(side="left")
        ttk.Button(hb, text="Buka folder output", command=lambda: self._open_path(Path(self.s["harian_out"]))).pack(side="left", padx=6)
        self.tql_file = tk.Label(hb, text="", bg=S.PANEL, fg=S.SUB, font=S.F["small"])
        self.tql_file.pack(side="left", padx=8)
        self.tql_txt = tk.Text(ct.body, height=12, font=S.F["mono"], bd=0, wrap="char", padx=8, pady=6,
                               highlightthickness=1, highlightbackground=S.LINE)
        self.tql_txt.pack(fill="both", expand=True, padx=10, pady=8)

    def _tarik_count(self, _e=None):
        self.tarik_txt.edit_modified(False)
        toks = self.tarik_txt.get("1.0", "end").replace(",", " ").split()
        self.tql_sites.set(" ".join(toks))
        n_cl = sum(1 for t in toks if t.upper().startswith("H_"))
        self.tarik_n.configure(text=f"{len(toks)} entri" + (f" ({n_cl} cluster)" if n_cl else ""))

    def _prs_info_update(self):
        from core.prs import presets as P
        p = P.canonical(self.prs_preset.get())
        if p is None:
            return
        m = P.PRESETS[p]
        src = ("system counter (sama di semua IP)" if not any(m.values())
               else " · ".join(f"IP{ip}: {f}" if ip != "*" else f"semua IP: {f}" for ip, f in m.items()))
        wn = sorted(Path(self.s["wholenet"]).glob("*.csv")) if Path(self.s["wholenet"]).exists() else []
        sh = "  |  ".join(f"{n} · {g} · {k} counter" + (f" ({r[:170]}{'…' if len(r) > 170 else ''})" if r else "")
                          for n, g, k, r in P.summary_of(p))
        self.prs_info.configure(text=f"isi: {sh}\n{P.GUNA.get(p, '')} · {src}\nwhole-network tersimpan: "
                                     + (", ".join(x.name for x in wn) if wn else "BELUM ADA — masukkan LTE/NR_Cell_WholeNetwork_*.csv di tab Data"))

    def _expand_sites(self, toks, cells):
        """Tower ID apa adanya; nama cluster (H_…) diurai lewat siteref F3."""
        sites = []
        for t in toks:
            if t.upper().startswith("H_"):
                if cells is None:
                    raise runtime.DataTidakAda(f"{t}: nama cluster butuh siteref yang sudah dibangun (tab Siteref)")
                got = sorted(cells.loc[cells["cluster"].astype(str).str.upper() == t.upper(), "tower"].dropna().unique())
                log.info("cluster %s → %d tower", t, len(got))
                sites += got
            else:
                sites.append(t.upper())
        return list(dict.fromkeys(sites))

    def _tracker_note_fn(self, sites):
        """Keterangan Tracker untuk site yang tidak ditemukan: operator, Keep/Drop, MOCN, pasangan."""
        snap = self.tracker_snap
        if snap is None:
            return None
        t = snap.drop_duplicates("Site ID Final").set_index("Site ID Final")
        old2fin = dict(zip(snap["Site ID Old"].astype(str), snap["Site ID Final"]))
        asked = set(sites)

        def note(site):
            if site not in t.index:
                return "tidak ada di siteref maupun Master Tracker yang dimuat (site baru / di luar cakupan siteref) — perbarui siteref (W36)"
            r = t.loc[site]
            pair = str(r.get("Pair Site ID", "") or "").strip()
            pf = old2fin.get(pair, pair)
            bits = [str(r.get(k, "")) for k in ("Operator", "Keep/Drop", "MOCN Status") if str(r.get(k, "")) not in ("", "nan", "<NA>")]
            drop = str(r.get("Keep/Drop", "")).upper().startswith("DROP")
            if drop and pf and pf not in ("nan", "<NA>", "-", "None", "0"):   # pasangan hanya relevan untuk site DROP
                bits.append(f"pasangan {pf}" + (" (ada di daftar)" if pf in asked else ""))
            if drop:
                bits.append("site DROP: cell-nya tidak ada lagi, KPI ikut site KEEP pasangannya")
            return " · ".join(bits)
        return note

    def _prs_cepat(self):
        from core.prs import presets as P, xml_builder as B
        toks = self.tarik_txt.get("1.0", "end").replace(",", " ").split()
        s, cells = dict(self.s), self.sr_cells
        preset, begin, end = self.prs_preset.get(), self.prs_begin.get().strip(), self.prs_end.get().strip()
        fr = getattr(self, "_prs_frame", None)
        lanjut = list(getattr(fr, "exports", {}).values()) if fr is not None and self._prs_win is not None \
            and self._prs_win.winfo_exists() else []
        if not toks:
            log.warning("daftar site kosong")
            return
        note_fn = None
        per_cl = bool(self.tarik_per_cluster.get())

        def work(p):
            nonlocal note_fn
            sites = self._expand_sites(toks, cells)
            note_fn = self._tracker_note_fn(sites)
            wn = sorted(Path(s["wholenet"]).glob("*.csv")) if Path(s["wholenet"]).exists() else []
            p.total = len(wn) + 1
            exports = []
            for i, f in enumerate(wn):
                p.step(i, f"baca {f.name}")
                key = (str(f), f.stat().st_mtime)
                if key not in self._wn_cache:
                    try:
                        self._wn_cache[key] = B.load_export(f)
                    except ValueError as e:          # mis. CELL_SECTOR_EQUIP: bukan objek cell → dilewati, bukan gagal
                        log.info("whole-network %s dilewati: %s", f.name, str(e).split(": ")[-1])
                        self._wn_cache[key] = None
                if self._wn_cache[key] is not None:
                    exports.append(self._wn_cache[key])
            if not exports and lanjut:
                exports = lanjut
                log.info("memakai %d whole-network yang dimuat di jendela Lanjutan", len(exports))
            p.step(len(wn), "susun XML")
            out = Path(s["harian_out"]) / "prs_xml"
            if per_cl:                       # F6 F: satu XML per cluster (per IP), nama berkas/report = cluster
                from core import per_cluster as PC, submission_plan as SP
                grup = SP.per_cluster(sites, self._plan_map(s), cells)
                out = out / f"per_cluster_{datetime.now():%Y%m%d_%H%M%S}"
                written = PC.xml(preset, grup, exports, out, begin, end, annotate=note_fn, log=log.info, warn=log.warning)
                log.info("XML PRS per cluster: %d cluster, %d berkas di %s", len(grup), len(written), out)
                return written
            written, rep = P.run(preset, sites, exports, out, begin, end, annotate=note_fn)
            log.info("XML PRS: %d berkas di %s%s", len(written), out, f" · ringkasan {rep.name}" if rep else "")
            return written
        self.job("prs", work, lambda w: self.prs_info.configure(
            text="\n".join(self.prs_info.cget("text").split("\n")[:3]) + "\nterakhir: " + ", ".join(x.name for x in w)))

    def _prs_terjadwal(self, terpisah=False):
        """Template harian UTAMA (F8-2): ZMG_Harian pagi (5 sub-report) + 4G_Workable_Daily sore, per IP, by NE, Yesterday.
        terpisah=True: juga template terpisah lama (4G_KPI_Daily, Hourly_Core, TA/ASM/RSSI) sebagai opsi. → buka folder."""
        def work():
            from core.prs import scheduled as SC
            ps = SC.tulis_semua() if terpisah else SC.tulis_harian()
            log.info("template terjadwal: %d XML di %s · objek by NE: saat membuat jadwal pilih SEMUA NE · "
                     "di PRS: impor → Scheduled Report Periodic Day, start 05:00–06:00, format CSV + compress",
                     len(ps), SC.OUT, SC.GROUPS.name)
            return SC.OUT
        self.job("template terjadwal", work, lambda out: self._open_path(out))

    def _wholenet_pick(self):
        """Whole-network LTE/NR per IP disalin ke state/wholenet (sekali; dipakai PRS cepat & deteksi IP)."""
        import shutil
        ps = filedialog.askopenfilenames(filetypes=[("CSV", "*.csv"), ("Semua", "*.*")])
        if not ps:
            return
        d = Path(self.s["wholenet"])
        d.mkdir(parents=True, exist_ok=True)
        for p in ps:
            shutil.copy(p, d / Path(p).name)
            log.info("whole-network → %s", Path(p).name)
        self._prs_info_update()

    def _prs_lanjutan(self):
        """Jendela pembangun lama (pustaka, export, KPI per butir, mode view/empty) — untuk kebutuhan di luar preset."""
        if self._prs_win is not None and self._prs_win.winfo_exists():
            self._prs_win.lift()
            return
        from ui.prs_xml_tab import PrsXmlFrame
        w = tk.Toplevel(self)
        w.title("XML PRS — lanjutan")
        w.geometry("1300x820")
        self._prs_frame = PrsXmlFrame(w)
        self._prs_frame.pack(fill="both", expand=True)
        self._prs_win = w

    def _tql(self):
        toks = self.tarik_txt.get("1.0", "end").replace(",", " ").split()
        s, cells = dict(self.s), self.sr_cells
        if self.tarik_per_cluster.get():
            return self._tql_per_cluster(toks, s, cells)

        def work():
            # impor di thread kerja: engine_v19 + query_gen dingin ~1,8 s di Windows (G2.10, TQL membekukan jendela)
            from core import query_gen as Q
            from core.legacy import engine_v19 as E
            sites = self._expand_sites(toks, cells)
            if not sites:
                raise runtime.DataTidakAda("isi site atau nama cluster (cluster butuh siteref yang sudah dibangun)")
            cache = self._cache_json(s, cells, prefer_f3=True, towers=sites)
            if cache is None:
                raise runtime.DataTidakAda("TQL butuh siteref: pilih Siteref cache (tab Siteref) atau bangun siteref dulu")
            r = E.generate_tql(sites, str(cache))
            if not r.get("sites_matched"):
                for w in r.get("warnings", [])[:3]:
                    if not w.startswith("Site not found"):
                        raise runtime.KontrakRusak(f"TQL: {w}")
            r, n_sf, n_xl_dup = Q.sf_only(r)
            if n_xl_dup:
                log.info("4G SF: %d cell ber-parent XL dibuang dari blok SF (sudah tercakup query 4G XL via Entity ID); "
                         "sisa %d cell SF → %d kriteria (diringkas per parent, mis. ZJKT2DM6827-)", n_xl_dup, n_sf,
                         len(Q._criteria(r["tql_4g_sf"])))
            if not n_sf:
                log.info("4G SF: tidak ada cell SF untuk site ini — tarikan 4G SF tidak perlu")
            out = Path(s["harian_out"]) / f"TQL_{len(sites)}site_{datetime.now():%Y%m%d_%H%M}.txt"
            out.parent.mkdir(parents=True, exist_ok=True)
            n = Q.write_split(r, out)
            log.info("TQL %d site → %s · query per blok: 2G %d, 4G XL %d, 4G SF %d (maks 64 kriteria)", len(sites), out.name,
                     len(n["tql_2g"]), len(n["tql_4g_xl"]), len(n["tql_4g_sf"]))
            if r.get("sites_unmatched"):
                um = r["sites_unmatched"]
                log.warning("%d/%d site tidak ada di siteref %s — tidak masuk TQL:", len(um), len(sites), cache.name)
                note = self._tracker_note_fn(sites)
                grup: dict = {}
                for x in um:                             # dikelompokkan per keterangan supaya log tetap terbaca
                    k = note(x) if note else "muat Tracker untuk keterangan"
                    grup.setdefault(k if "pasangan" not in k else x + " — " + k, []).append(x)
                for k, xs in sorted(grup.items(), key=lambda kv: -len(kv[1])):
                    if len(xs) == 1 and xs[0] in k:
                        log.warning("  %s", k)
                    else:
                        log.warning("  %d site — %s: %s", len(xs), k, ", ".join(xs))
            return n, out, sites, r.get("sites_unmatched", [])

        def fin(res):
            n, out, sites, um = res
            self.tql_info.configure(text=f"2G {len(n['tql_2g'])} · 4G XL {len(n['tql_4g_xl'])} · 4G SF {len(n['tql_4g_sf'])} query")
            self.tql_file.configure(text=f"{out} · {len(sites) - len(um)}/{len(sites)} site masuk TQL")
            self.tql_txt.delete("1.0", "end")
            self.tql_txt.insert("1.0", out.read_text(encoding="utf-8"))
        self.job("tql", work, fin)

    def _tql_per_cluster(self, toks, s, cells):
        """F6 F: satu berkas TQL per cluster (<cluster>.txt), site dari daftar (mis. 'Dari Submission Plan')."""
        def work():
            from core import per_cluster as PC, submission_plan as SP
            sites = self._expand_sites(toks, cells)
            if not sites:
                raise runtime.DataTidakAda("isi site atau muat dari Submission Plan")
            cache = self._cache_json(s, cells, prefer_f3=True, towers=sites)
            if cache is None:
                raise runtime.DataTidakAda("TQL butuh siteref: pilih Siteref cache (tab Siteref) atau bangun siteref dulu")
            grup = SP.per_cluster(sites, self._plan_map(s), cells)
            out = Path(s["harian_out"]) / f"TQL_per_cluster_{datetime.now():%Y%m%d_%H%M}"
            h = PC.tql(grup, cache, out, log=log.info)
            um_all = [x for r in h for x in r["tidak_cocok"]]
            if um_all:
                log.warning("%d site tidak ada di siteref — tidak masuk TQL: %s", len(um_all), ", ".join(um_all))
            teks = "\n\n".join(f"===== {r['cluster']} ({r['berkas'].name}) =====\n" + r["berkas"].read_text(encoding="utf-8")
                               for r in h)
            log.info("TQL per cluster: %d cluster di %s", len(grup), out)
            return out, h, teks, sites, um_all

        def fin(res):
            out, ringkas, teks, sites, um = res
            self.tql_info.configure(text=f"{len(ringkas)} cluster")
            self.tql_file.configure(text=f"{out} · {len(sites) - len(um)}/{len(sites)} site masuk TQL")
            self.tql_txt.delete("1.0", "end")
            self.tql_txt.insert("1.0", teks)
        self.job("tql", work, fin)

    def _clip(self, text):
        self.clipboard_clear()
        self.clipboard_append(text)
        log.info("disalin ke clipboard (%d karakter)", len(text))

    # ── Data (Masuk) ────────────────────────────────────────────────────
    def _tab_data(self, f):
        drop = tk.Frame(f, bg=S.PANEL, highlightthickness=1, highlightbackground="#8E99A8")
        drop.pack(fill="x", pady=(0, 10))
        tl = tk.Frame(drop, bg=S.PANEL)
        tl.pack(side="left", padx=14, pady=10)
        tk.Label(tl, text="Masuk", bg=S.PANEL, fg=S.INK, font=S.F["h2"]).pack(anchor="w")
        tk.Label(tl, text="jenis berkas dibaca dari isinya, bukan dari nama", bg=S.PANEL, fg=S.SUB,
                 font=S.F["small"]).pack(anchor="w")
        rr = tk.Frame(drop, bg=S.PANEL)
        rr.pack(side="right", padx=14)
        ttk.Label(rr, text="IP PRS cadangan", style="PanelSub.TLabel").pack(side="left", padx=(0, 4))
        self.prs_ip = tk.StringVar(value="")
        ttk.Entry(rr, textvariable=self.prs_ip, width=6).pack(side="left", padx=(0, 12))
        ttk.Button(rr, text="Pilih berkas…", command=self._data_add).pack(side="left", padx=(0, 6))
        ttk.Button(rr, text="Proses semua", style="Primary.TButton", command=self._data_process).pack(side="left")
        # F5: satu folder inbox tiap pagi (hasil scheduled report PRS + tarikan PMOWS) → arsip KPI Parquet
        ib = tk.Frame(f, bg=S.PANEL, highlightthickness=1, highlightbackground=S.LINE)
        ib.pack(fill="x", pady=(0, 10))
        il = tk.Frame(ib, bg=S.PANEL)
        il.pack(side="left", padx=14, pady=8)
        tk.Label(il, text="Inbox harian → arsip KPI", bg=S.PANEL, fg=S.INK, font=S.F["h2"]).pack(anchor="w")
        self.inbox_lbl = tk.Label(il, text="", bg=S.PANEL, fg=S.SUB, font=S.F["small"], justify="left", anchor="w")
        self.inbox_lbl.pack(anchor="w")
        ir = tk.Frame(ib, bg=S.PANEL)
        ir.pack(side="right", padx=14)
        ttk.Button(ir, text="Folder inbox…", command=self._inbox_pick).pack(side="left", padx=(0, 6))
        ttk.Button(ir, text="Buka arsip", command=lambda: self._open_path(Path(self.s["kpi_archive"]))).pack(side="left", padx=(0, 6))
        ttk.Button(ir, text="Migrasi PMOWS lama…", command=self._migrasi_pmows).pack(side="left", padx=(0, 6))
        ttk.Button(ir, text="Proses inbox", style="Primary.TButton", command=self._inbox_process).pack(side="left")
        c = card(f, "Antrean")
        a, self.tv_in = tree(c.body, ("berkas", "jenis", "sumber", "tech", "ip", "tanggal", "alasan", "tujuan", "ter-resolve", "status"),
                             {"berkas": 320, "jenis": 115, "sumber": 75, "tech": 55, "ip": 45, "tanggal": 85,
                              "alasan": 280, "tujuan": 140, "ter-resolve": 120, "status": 80}, 9)
        a.pack(fill="both", expand=True)
        self.inbox: list = []
        h = card(f, "Riwayat ingest — batalkan batch yang salah, lalu tarik ulang", fill="x", expand=False,
                 side="bottom", pady=(10, 0))
        hb = tk.Frame(h.body, bg=S.PANEL)
        hb.pack(fill="x", padx=8, pady=(6, 0))
        ttk.Button(hb, text="Muat riwayat", command=self._hist_load).pack(side="left", padx=(0, 6))
        ttk.Button(hb, text="Batalkan batch terpilih…", command=self._hist_undo).pack(side="left")
        tk.Label(hb, text="undo MENGHAPUS baris batch; data lama yang sempat tertimpa tidak kembali",
                 bg=S.PANEL, fg=S.SUB, font=S.F["small"]).pack(side="left", padx=10)
        a2, self.tv_hist = tree(h.body, ("arsip", "batch", "berkas", "tech", "grain/ip", "tanggal", "baris", "waktu"),
                                {"arsip": 60, "batch": 150, "berkas": 330, "tech": 60, "grain/ip": 70, "tanggal": 170,
                                 "baris": 80, "waktu": 140}, 6)
        a2.pack(fill="x")

    # ── Inbox harian → arsip KPI (F5) ───────────────────────────────────
    def _inbox_files(self, d=None) -> list[Path]:
        d = Path(d or self.s["inbox_dir"])
        return sorted(p for p in d.iterdir() if p.is_file() and p.suffix.lower() in (".csv", ".zip", ".xlsx")) \
            if d.is_dir() else []

    def _inbox_label(self, n_baru=None):
        from core import arsip_kpi as A
        root = Path(self.s["kpi_archive"])
        uk = A.ukuran(root) if root.exists() else {}
        kat = A.katalog(root) if root.exists() else []
        n = len(self._inbox_files()) if n_baru is None else n_baru
        akhir = max((r["waktu_masuk"] for r in kat), default="")
        tot, pakai, bebas = A.disk(root)
        wn = self.s.get("wholenet") if A.nr_siap(self.s.get("wholenet")) else None   # NR dibaca di latar (start)
        _wd = Path(self.s.get("wholenet") or "")
        if wn is None and not getattr(self, "_nr_hangat", False) and _wd.is_dir() and any(_wd.glob("NR_*.csv")):
            self._nr_hangat = True
            import threading
            threading.Thread(target=lambda: (A.hitung_nr(self.s.get("wholenet")), self.ui(self._inbox_label)),
                             daemon=True).start()
        from core.prs import scheduled as SC
        tg, _ = SC.tugas_terjadwal([x.strip() for x in self.s.get("template_terjadwal_lain", "").split(",")])
        lte_ok = A.lte_siap(self.s.get("wholenet"))
        if not lte_ok and not getattr(self, "_lte_hangat", False) and _wd.is_dir() and any(_wd.glob("LTE_*.csv")):
            # LTE ±370 MB → hitung di latar sekali (hanya bila berkasnya ada)
            self._lte_hangat = True
            import threading
            threading.Thread(target=lambda: (A.hitung_lte(self.s.get("wholenet")), self.ui(self._inbox_label)),
                             daemon=True).start()
        pj = A.proyeksi(root, int(self.s["hourly_penuh"]), int(self.s["hourly_hari"]), wn, tugas=tg, lte=lte_ok)
        # F8-6: proyeksi = tugas terjadwal nyata (ZMG_Harian pagi + 4G_Workable_Daily sore + template_terjadwal_lain)
        tk = sorted((k, v) for k, v in pj.items() if v.get("tugas") and "gb_hari" in v)
        bulan = sum(v.get("gb_bulan", 0) for _, v in tk)
        tetap = sum(v.get("gb_tetap", 0) for _, v in tk)
        kira = [f"{k[0]} {k[1]}" for k, v in tk if v.get("perkiraan") or v.get("dugaan")]
        teks_pj = ("proyeksi tugas terjadwal (ZMG_Harian pagi + 4G_Workable_Daily sore): "
                   + " · ".join(f"{k[0]} {k[1]} {v['counter']} counter × {v['lingkup']:,} obj → "
                                + (f"{v['gb_bulan']:.2f} GB/bulan" if "gb_bulan" in v else f"tetap {v['gb_tetap']:.2f} GB")
                                for k, v in tk)
                   + f" · total ±{bulan:.1f} GB/bulan + {tetap:.1f} GB tetap"
                   + (f" (perkiraan/dugaan: {', '.join(kira)})" if kira else ""))
        kd = A.ketahanan_disk(root, int(self.s["hourly_penuh"]), int(self.s["hourly_hari"]), pj=pj, wholenet=wn)
        bahaya = kd["bebas"] < A.DISK_MIN_GB or kd["bebas"] < kd["kebutuhan"]
        teks_pj += ("\n" + f"disk: kebutuhan {kd['hari']} hari ke depan {kd['kebutuhan']:.1f} GB · "
                    + (f"cukup untuk ±{kd['cukup_hari']:,} hari".replace(",", ".") if kd["cukup_hari"] is not None
                       else ("tidak habis dengan proyeksi sekarang" if kd["n_sumber"] else "belum ada tarikan untuk proyeksi"))
                    + (" · WARNING: sisa < kebutuhan 60 hari atau < 10 GB" if bahaya else ""))
        self.inbox_lbl.configure(
            fg=S.ERR if bahaya else S.SUB,
            text=(f"inbox {self.s['inbox_dir']} · {n} berkas CSV/zip menunggu"
                  f"\narsip {self.s['kpi_archive']} · " + (", ".join(f"{t} {g} {mb:.0f} MB" for (t, g), mb in sorted(uk.items()))
                                                           or "kosong")
                  + (f" · {len(kat)} batch, terakhir {akhir}" if kat else "")
                  + f"\ndisk {Path(root).anchor or root}: terpakai {pakai / tot:.0%} · sisa {bebas:.1f} GB dari {tot:.0f} GB"
                  + f" · hourly penuh {self.s['hourly_penuh']} hari, busy hour s/d {self.s['hourly_hari']} hari, mentah {self.s['raw_hari']} hari"
                  + f"\n{teks_pj}"))

    def _migrasi_pmows(self):
        """Arsip PMOWS lama (format panjang, state/archive) → store bersama. Dry-run dulu, lalu konfirmasi."""
        s = dict(self.s)

        def kering():
            from core import arsip_kpi as A
            return A.migrasi_pmows(s["archive"], s["kpi_archive"], dry_run=True, log=log.info)

        def tanya(lap):
            from tkinter import messagebox
            isi = [r for r in lap if r["status"] == "dry-run"]
            if not isi:
                log.info("migrasi PMOWS: tidak ada yang perlu dimigrasi")
                return
            teks = "\n".join(f"{r['tech']} {r['grain_lama']}: {r['tanggal']} tanggal, {r['baris_lebar']:,} baris lebar, "
                             f"{r['cell']:,} cell, {r['indikator']} indikator" for r in isi)
            if not messagebox.askyesno("Migrasi arsip PMOWS",
                                       f"Dry-run:\n{teks}\n\nTulis ke store bersama ({s['kpi_archive']})?\n"
                                       "Arsip lama TIDAK dihapus (masih dibaca Workable/SSH/laporan)."):
                return

            def jalan():
                from core import arsip_kpi as A
                return A.migrasi_pmows(s["archive"], s["kpi_archive"], dry_run=False, log=log.info)
            self.job("migrasi PMOWS", jalan, lambda _: self._inbox_label())
        self.job("migrasi PMOWS (dry-run)", kering, tanya)

    def _inbox_pick(self):
        d = filedialog.askdirectory(initialdir=self.s["inbox_dir"] if Path(self.s["inbox_dir"]).exists() else None)
        if d:
            self.s["inbox_dir"] = d
            save_settings(self.s)
            self._inbox_label()

    def _inbox_check(self):
        """Saat start: hitung berkas menunggu + retensi (hourly lewat N hari, mentah lewat 30 hari). Di latar."""
        s = dict(self.s)

        def work(p, c):
            from core import arsip_kpi as A
            Path(s["inbox_dir"]).mkdir(parents=True, exist_ok=True)
            A.retensi_hourly(s["kpi_archive"], int(s["hourly_hari"]), log=log.info)
            A.bersihkan_raw(s["raw_dir"], int(s["raw_hari"]), log=log.info)
            A.kompaksi(s["kpi_archive"], penuh=int(s["hourly_penuh"]), simpan=int(s["hourly_hari"]), log=log.info, cancel=c)
            if s.get("tulis_arsip_lama", "0") != "1" and not (Path(s["archive"]) / "_READONLY.txt").exists():
                A.kunci_arsip_lama(s["archive"], log=log.info)      # F7-14: read-only, tidak dihapus
            from core.prs import scheduled as SC
            tg, _ = SC.tugas_terjadwal([x.strip() for x in s.get("template_terjadwal_lain", "").split(",")])
            w = A.peringatan_disk(s["kpi_archive"], int(s["hourly_penuh"]), int(s["hourly_hari"]), wholenet=s.get("wholenet"),
                                  tugas=tg)
            if w:
                log.warning(w)
            n = len(self._inbox_files(s["inbox_dir"]))
            if n:
                log.info("inbox: %d berkas CSV/zip menunggu di %s — klik 'Proses inbox' (tab Data)", n, s["inbox_dir"])
            return n
        self.job("cek inbox", work, lambda n: self._inbox_label(n))

    def _inbox_process(self):
        s = dict(self.s)
        files = self._inbox_files()
        if not files:
            log.warning("inbox kosong (%s) — taruh hasil scheduled report PRS (zip/CSV) dan tarikan PMOWS di folder itu",
                        s["inbox_dir"])
            return
        def work(p, c):
            import shutil
            import pandas as pd
            from core import arsip_kpi as A, inbox
            from core.archive import ingest as pm
            p.total = len(files)
            n_ok = n_lewat = n_gagal = n_skip = 0
            for k, f in enumerate(files):
                if c.is_set():
                    log.warning("dihentikan: %d dari %d berkas diproses; sisanya tetap di inbox", k, len(files))
                    break
                p.step(k, f.name)
                try:
                    if f.suffix.lower() == ".zip":
                        if not A.zip_prs(f):
                            log.info("lewati %s: zip tanpa hasil report PRS — dibiarkan di inbox", f.name)
                            n_skip += 1
                            continue
                        jenis = "PRS_RESULT"
                    elif f.suffix.lower() == ".xlsx":            # F8-3: ekspor Excel PRS (sheet per sub-report)
                        if not A.xlsx_prs(f):
                            log.info("lewati %s: workbook tanpa hasil report PRS — pakai tab Data 'Pilih berkas…'", f.name)
                            n_skip += 1
                            continue
                        jenis = "PRS_RESULT"
                    else:
                        jenis = inbox.detect(f).jenis
                    if jenis in ("PRS_RESULT", "PRS_QUERY", "PRS_EXPORT"):   # F7-4: ekspor tanpa pembuka (5G RSSI) ikut
                        r = A.ingest(f, s["kpi_archive"], s["raw_dir"], log.info, c, pindahkan=True,
                                     workable_dir=s["prs_result"])
                        n_ok += sum(x["status"] == "masuk" for x in r)
                        n_lewat += sum(x["status"] == "lewat" for x in r)
                    elif jenis.startswith("PMOWS_") and jenis != "PMOWS_MAPPING":
                        # store bersama (format lebar). F7-14: arsip PMOWS lama read-only — ditulis hanya bila saklar
                        # rollback 'tulis_arsip_lama' = "1"
                        if s.get("tulis_arsip_lama", "0") == "1":
                            cat = pd.read_parquet(s["catalog"])
                            pm.ingest_one(f, cat, Path(s["archive"]), self._siteref_for_ingest(s), "inbox", False, False)
                        r = A.ingest(f, s["kpi_archive"], s["raw_dir"], log.info, c, pindahkan=True,
                                     tech_pmows=inbox.detect(f).tech)
                        n_ok += sum(x["status"] == "masuk" for x in r)
                        n_lewat += sum(x["status"] == "lewat" for x in r)
                    else:
                        log.info("lewati %s (%s): bukan hasil PRS / tarikan PMOWS — pakai 'Pilih berkas…'", f.name, jenis)
                        n_skip += 1
                except runtime.Dibatalkan:
                    log.warning("%s: dibatalkan — berkas tetap di inbox", f.name)
                    break
                except runtime.Ambigu as e:                 # bukan data yang dikenal → dibiarkan, bukan galat
                    log.info("lewati %s: %s", f.name, str(e).split(": ", 1)[-1])
                    n_skip += 1
                except (Exception, SystemExit) as e:  # noqa: BLE001 — satu berkas rusak tidak menghentikan yang lain
                    log.error("%s: %s — berkas tetap di inbox", f.name, e)
                    n_gagal += 1
            p.step(len(files), "kompaksi")
            A.retensi_hourly(s["kpi_archive"], int(s["hourly_hari"]), log=log.info)
            A.kompaksi(s["kpi_archive"], penuh=int(s["hourly_penuh"]), simpan=int(s["hourly_hari"]), log=log.info, cancel=c)
            w = A.peringatan_disk(s["kpi_archive"], int(s["hourly_penuh"]), int(s["hourly_hari"]), wholenet=s.get("wholenet"))
            if w:
                log.warning(w)
            log.info("inbox: %d batch masuk, %d lewat (sudah ada), %d dilewati, %d gagal", n_ok, n_lewat, n_skip, n_gagal)
            return None
        self.job("inbox", work, lambda _: self._inbox_label())

    def _hist_load(self):
        s = dict(self.s)

        def work():
            from core import arsip_kpi as A
            from core.archive import ingest as pm, prs_ingest
            rows = []
            for r in A.katalog(s["kpi_archive"]):                # F7-14: store bersama (PRS + PMOWS) = sumber utama
                if r.get("status") != "aktif":
                    continue
                tg = r["tgl_min"] if r["tgl_min"] == r["tgl_max"] else f"{r['tgl_min']}..{r['tgl_max']}"
                rows.append((f"store {r['sumber']}", r["batch"], r["berkas"], r["tech"], r["grain"], tg,
                             f"{int(r['baris']):,}" if str(r.get("baris", "")).isdigit() else "", r["waktu_masuk"][:16]))
            lama = [] if (Path(s["archive"]) / "_READONLY.txt").exists() else pm.list_batches(Path(s["archive"]))
            for r in lama:
                d = r.get("dates") or r.get("tanggal") or []
                d = [str(x)[:10] for x in d] if isinstance(d, list) else d
                d = (d[0] if len(d) == 1 else f"{d[0]}..{d[-1]}") if isinstance(d, list) and d else str(d or "")
                waktu = r.get("ingested_at", "")
                try:  # ledger menyimpan UTC; tampilkan waktu lokal seperti riwayat PRS
                    waktu = datetime.fromisoformat(str(waktu)).astimezone().strftime("%Y-%m-%d %H:%M")
                except ValueError:
                    waktu = str(waktu)[:16]
                rows.append(("PMOWS", r["batch_id"], Path(str(r.get("file", r.get("source", "")))).name,
                             r.get("tech", ""), r.get("grain", ""), d, f"{r.get('rows', r.get('rows_written', '')):,}"
                             if isinstance(r.get("rows", r.get("rows_written")), int) else "", waktu))
            for r in prs_ingest.list_files(s["archive_prs"]):
                rows.append(("PRS", r["batch_id"], "", r["tech"], f"IP{r['ip']}", r["tanggal"], "",
                             datetime.fromtimestamp(r["mtime"]).strftime("%Y-%m-%d %H:%M")))
            return rows
        self.job("riwayat", work, lambda rows: (fill(self.tv_hist, rows), log.info("riwayat ingest: %d batch", len(rows))))

    def _hist_undo(self):
        from tkinter import messagebox
        sel = self.tv_hist.selection()
        if not sel:
            log.warning("pilih satu batch di Riwayat ingest dulu")
            return
        arsip, bid, berkas, tech, gi, tgl = self.tv_hist.item(sel[0], "values")[:6]
        if not messagebox.askyesno("Batalkan batch", f"Hapus semua baris batch {bid}\n{berkas}\n{arsip} {tech} {gi} {tgl}?\n\n"
                                   "Tidak bisa dikembalikan. Setelah ini tarik ulang berkas yang benar."):
            return
        s = dict(self.s)

        def work():
            from core import arsip_kpi as A
            from core.archive import ingest as pm, prs_ingest
            if arsip.startswith("store"):                          # F7-14: batal batch di store bersama
                r = A.batal_batch(s["kpi_archive"], bid, log=log.info)
            elif arsip == "PMOWS":
                if (Path(s["archive"]) / "_READONLY.txt").exists():
                    raise runtime.KontrakRusak("arsip PMOWS lama read-only (F7-14) — batalkan batch di store bersama")
                r = pm.undo_batch(Path(s["archive"]), bid)
            else:
                r = prs_ingest.undo(s["archive_prs"], bid)
            log.info("batch %s dibatalkan: %s baris dihapus dari %s partisi", bid, f"{r['rows_removed']:,}",
                     len(r["partitions"]) if isinstance(r["partitions"], list) else r["partitions"])
            return r
        self.job("undo", work, lambda r: (self._hist_load(), self._refresh_versions()))

    def _inbox_mark(self, it, st):
        # panggilan dari thread pekerja bisa tiba SETELAH job selesai; status akhir tidak boleh ditimpa "proses…"
        if it[1] not in ("antri", "proses…"):
            return
        it[1] = st
        self._data_show(([], []))

    def _data_add(self):
        from core import inbox
        ps = filedialog.askopenfilenames()
        if not ps:
            return

        def work():
            ok, bad = inbox.detect_many(ps)
            for d in ok:
                log.info("%s → %s (%s)", d.path.name, d.jenis, d.alasan)
            for p, e in bad:
                log.warning("%s: %s", p.name, e)
            return ok, bad
        self.job("deteksi", work, self._data_show)

    def _data_show(self, res):
        ok, bad = res
        self.inbox += [[d, "antri"] for d in ok]
        rows = [(d.path.name, d.jenis, d.sumber, d.tech, d.ip, d.tanggal, d.alasan, d.tujuan,
                 getattr(d, "resolve", ""), st) for d, st in self.inbox]
        rows += [(p.name, "?", "", "", "", "", e, "tanya pengguna", "", "ambigu") for p, e in bad]
        fill(self.tv_in, rows)

    def _ip_for(self, d, fallback: str = "") -> str:
        """IP PRS: tag #TOWER# di berkas dicari di whole-network yang tersimpan (_69 / _197)."""
        from core.archive.prs_ingest import TAG
        from core.prs import xml_builder as B
        wn_dir = Path(self.s["wholenet"])
        wn = sorted(wn_dir.glob("*.csv")) if wn_dir.exists() else []
        tags = set(TAG.findall(d.path.read_text(encoding="utf-8-sig", errors="replace")[:500000]))
        for p in wn:
            ex = B.load_export(p)
            hit = tags & set(ex.index)
            if hit:
                log.info("IP%s: %s ditemukan di %s", ex.ip, sorted(hit)[:3], p.name)
                return ex.ip
        ip = fallback or "unknown"
        log.warning("%s: site %s tidak ditemukan di whole-network tersimpan — IP '%s'", d.path.name, sorted(tags)[:3], ip)
        return ip

    @staticmethod
    def _resolve_rate(d, cells) -> str:
        """% entity batch yang punya tower di siteref tunggal (Resolver, jalur indeks)."""
        import pandas as pd
        from core.resolver import Resolver
        if cells is None:
            log.warning("%s: siteref belum dibangun — %% ter-resolve tidak dihitung", d.path.name)
            return "siteref?"
        if d.sumber == "PMOWS":
            ents = pd.read_csv(d.path, usecols=["MOEntity"], dtype=str)["MOEntity"]
        elif d.jenis == "PRS_RESULT":                  # F10-1: baca longgar — ASM/TA/RSSI bukan Workable, bukan galat
            from core import inbox as IB
            ents = IB.entitas_cell(d)
            if ents is None:
                return "– (objek bukan cell)" if d.info.get("asm") else "–"
        else:
            from core.kpi_derive import read_prs_csv
            ents = read_prs_csv(d.path)["Cell Name"]
        r = Resolver(cells).rate(ents)
        log.info("%s: ter-resolve %s%% (%d/%d entity; pola %d, tidak %d)", d.path.name, r["persen"], r["indeks"],
                 r["entity"], r["pola"], r["tidak"])
        return f"{r['persen']}% ({r['indeks']}/{r['entity']})"

    def _peta_store(self, s, cells):
        """[F7-14] Peta cell → tower untuk store bersama: siteref F3 (sr_cells) bila dimuat; selain itu tabel siteref yang
        sama dengan ingest arsip lama (cache JSON). Dulu arsip lama mengisi site_id dari tabel ini saat ingest; tanpa
        penulisan ganda, store memakainya saat baca. Dipanggil di thread kerja."""
        if cells is not None:
            return cells
        src = self._siteref_for_ingest(s)
        if src is None:
            return None
        from core.ssh import siteref_tool
        fr = siteref_tool.read_siteref(Path(src))
        kol = {"entity": "cell", "site_id": "tower"}
        if not set(kol) <= set(fr.columns):
            return None
        fr = fr.rename(columns=kol)
        if "cluster" not in fr:
            fr["cluster"] = None
        return fr[["cell", "tower", "cluster"]].dropna(subset=["cell"]).drop_duplicates("cell")

    def _siteref_for_ingest(self, s) -> Path | None:
        """Ingest arsip butuh siteref tabel. Urutan: siteref F3 (cells.parquet, W36 > RAN 5G > cache)
        → cache JSON (dikonversi sekali) → tanpa siteref."""
        from core import siteref_model as SM
        f3 = SM.write_ingest_table(s["siteref_dir"], STATE / "siteref_for_ingest.parquet")
        if f3:
            log.info("ingest memakai siteref F3 (%s)", Path(s["siteref_dir"]).name)
            return f3
        src = s.get("siteref_cache") or ""
        if not src:
            log.warning("tanpa siteref: site_id hanya dari kolom MSC tarikan (4G XL sering kosong)")
            return None
        from core import siteref_cache as SC
        if SC.sniff(src) in ("excel", "parquet", "csv"):
            return Path(src)
        src = str(SC.ensure_json(src, STATE))
        from core.ssh import siteref_tool
        dst = STATE / "siteref_from_cache.parquet"
        if not dst.exists() or dst.stat().st_mtime < Path(src).stat().st_mtime:
            siteref_tool.convert(Path(src), dst)
            log.info("siteref cache → %s", dst.name)
        return dst

    def _data_process(self):
        import shutil
        items = [it for it in self.inbox if it[1] == "antri"]
        s = dict(self.s)
        cells = self.sr_cells
        ip_manual = self.prs_ip.get().strip()      # dibaca di thread UI; Tk tidak thread-safe

        if not items:
            log.warning("antrean kosong — Pilih berkas… dulu (berkas yang sudah 'selesai' tidak diproses ulang)")
            return

        def work(p, c):
            import pandas as pd
            from core.archive import ingest as pm, prs_ingest
            done = []
            p.total = len(items)
            for i, it in enumerate(items):
                d = it[0]
                if c.is_set():
                    log.warning("dihentikan: %d dari %d berkas diproses; sisanya tetap 'antri'", i, len(items))
                    break
                p.step(i, d.path.name)
                self.ui(self._inbox_mark, it, "proses…")
                try:
                    if d.sumber == "PMOWS" and d.jenis.startswith("PMOWS_") and d.jenis != "PMOWS_MAPPING":
                        if s.get("tulis_arsip_lama", "0") == "1":          # F7-14: saklar rollback; default store saja
                            cat = pd.read_parquet(s["catalog"])
                            pm.ingest_one(d.path, cat, Path(s["archive"]), self._siteref_for_ingest(s),
                                          "workbench", False, False)
                        from core import arsip_kpi as A
                        A.ingest(d.path, s["kpi_archive"], log=log.info, cancel=c, tech_pmows=d.tech)   # store bersama
                    elif d.jenis in ("PRS_EXPORT", "PRS_QUERY"):
                        prs_ingest.ingest(d.path, s["archive_prs"], self._ip_for(d, ip_manual), log.info)
                        from core import arsip_kpi as A
                        try:                                    # F7-4: arsip KPI (hygiene mentah); pelengkap, bukan syarat
                            A.ingest(d.path, s["kpi_archive"], log=log.info, cancel=c)
                        except runtime.KontrakRusak as e:       # mis. hanya user counter (tanpa kolom L./N.)
                            log.info("%s: arsip KPI dilewati — %s", d.path.name, str(e).split(": ", 1)[-1])
                    elif d.jenis == "PRS_RESULT":
                        if not d.info.get("workable"):      # F7-4: ASM / RSSI dll. → arsip KPI (dulu hanya referensi)
                            from core import arsip_kpi as A
                            A.ingest(d.path, s["kpi_archive"], log=log.info, cancel=c)
                        else:
                            Path(s["prs_result"]).mkdir(parents=True, exist_ok=True)
                            shutil.copy(d.path, Path(s["prs_result"]) / d.path.name)
                            log.info("hasil PRS Workable IP%s %s → %s (tab Workable, sumber PRS)", d.ip or "?", d.tanggal,
                                     Path(s["prs_result"]).name)
                            from core import arsip_kpi as A          # F9-2: juga ke arsip KPI (source=PRS, 4G 1d)
                            A.ingest(d.path, s["kpi_archive"], log=log.info, cancel=c)
                    elif d.jenis == "PRS_TEMPLATE":
                        Path(s["library"]).mkdir(parents=True, exist_ok=True)
                        shutil.copy(d.path, Path(s["library"]) / d.path.name)
                        log.info("template → pustaka %s", d.path.name)
                    elif d.jenis == "WHOLENET":
                        Path(s["wholenet"]).mkdir(parents=True, exist_ok=True)
                        shutil.copy(d.path, Path(s["wholenet"]) / d.path.name)
                        log.info("whole-network IP%s %s → indeks", d.ip, d.tech)
                    elif d.jenis == "MASTER_TRACKER":
                        self.ui(self._tracker_load, d.path)
                    else:
                        key = {"SITEREF_CACHE": "siteref_cache", "RINJANI": "rinjani", "RAN_5G": "ran5g",
                               "SSV_5G": "ssv5g", "HYGIENE": "hygiene", "TA_SSH": "ta_ssh",
                               "SSH_TRACKER": "ssh_tracker", "SUBMISSION_PLAN": "submission_plan"}.get(d.jenis)
                        if key:
                            s[key] = str(d.path)
                            log.info("%s dipakai sebagai %s", d.path.name, key)
                        else:
                            log.info("%s (%s): disimpan sebagai referensi", d.path.name, d.jenis)
                    if d.jenis.startswith(("PMOWS_4G", "PMOWS_2G", "PMOWS_5G", "PRS_")):
                        try:                                 # F10-1: % ter-resolve = informasi; arsip sudah tertulis
                            d.resolve = self._resolve_rate(d, cells)
                        except Exception as e:  # noqa: BLE001
                            d.resolve = "?"
                            log.info("%s: %% ter-resolve tidak dihitung — %s", d.path.name, str(e).split(": ", 1)[-1][:160])
                    done.append((it, "selesai"))
                except (Exception, SystemExit) as e:  # noqa: BLE001 — modul lama memakai SystemExit
                    log.error("%s: %s", d.path.name, e)
                    done.append((it, "gagal"))
            p.step(len(done), "")
            ok = sum(1 for _, st in done if st == "selesai")
            log.info("masuk: %d selesai, %d gagal, %d belum diproses", ok, len(done) - ok, len(items) - len(done))
            return done, s
        def fin(res):
            done, s2 = res
            for it, st in done:
                it[1] = st
            baru_ssh = s2.get("ssh_tracker") and s2.get("ssh_tracker") != self.s.get("ssh_tracker")
            self.s.update({k: v for k, v in s2.items() if k in DEFAULTS and k != "ui"})
            if baru_ssh:
                self.wd_remaining.set(True)
                self._ssh_tracker_label()
                self._ssh_tracker_match(self.s["ssh_tracker"])
            save_settings(self.s)
            self._refresh_versions()
            self._data_show(([], []))
            self._hist_load()
        self.job("masuk", work, fin)

    # ── Harian ──────────────────────────────────────────────────────────
    def _tab_harian(self, f):
        c = card(f, "Excel RNO harian (Process CSV)", fill="x", expand=False)
        g = tk.Frame(c.body, bg=S.PANEL, padx=14, pady=10)
        g.pack(fill="x")
        self.h_vars = {}
        for i, (k, t, d) in enumerate([("siteref_cache", "Siteref cache (cadangan)", False), ("harian_in", "Folder tarikan", True),
                                       ("harian_out", "Folder output", True)]):
            ttk.Label(g, text=t, style="PanelSub.TLabel").grid(row=i, column=0, sticky="w", pady=3)
            v = tk.StringVar(value=self.s.get(k, ""))
            self.h_vars[k] = v
            ttk.Entry(g, textvariable=v, width=100, font=S.F["mono"]).grid(row=i, column=1, padx=8, pady=3, sticky="w")
            ttk.Button(g, text="…", width=3, command=lambda k=k, d=d, v=v: v.set(self.pick(k, d) or v.get())).grid(row=i, column=2)
        ttk.Button(g, text="Proses", style="Primary.TButton", command=self._harian).grid(row=3, column=1, sticky="w", padx=8, pady=(8, 0))
        tk.Label(g, text="siteref: yang dibangun di tab Siteref dipakai lebih dulu; Siteref cache hanya bila siteref belum dibangun",
                 bg=S.PANEL, fg=S.SUB, font=S.F["small"]).grid(row=4, column=1, sticky="w", padx=8, pady=(4, 0))

    def _harian(self):
        from core.legacy import engine_v19 as E
        v = {k: x.get() for k, x in self.h_vars.items()}
        self.s.update(v)
        save_settings(self.s)

        class Q(queue.Queue):
            def put(self, m, *a, **k):
                if isinstance(m, dict) and m.get("type") == "log":
                    (log.warning if m.get("kind") in ("warn", "error") else log.info)(m.get("text", "").rstrip())

        def work():
            Path(v["harian_out"]).mkdir(parents=True, exist_ok=True)
            cache = self._cache_json(v, self.sr_cells)
            if cache is None:
                raise runtime.DataTidakAda("Harian butuh siteref: bangun siteref di tab Siteref, atau pilih Siteref cache")
            E.run_processing(cache_path=str(cache), input_dir=v["harian_in"], output_dir=v["harian_out"],
                             msg_queue=Q(), date_mode="No Split / Keep Full Input Range", no_split=False,
                             siteref_mode="snapshot")
        self.job("harian", work)

    # ── Workable Daily ──────────────────────────────────────────────────
    def _tab_workable(self, f):
        """Urutan prioritas site paling mudah dikejar (aturan PIC 8 Okt 2026; ambang di data/workable_daily_ambang.csv).
        workable_daily TIDAK diimpor di sini: modul itu menarik pandas + duckdb (±2,4 s) di thread UI saat jendela dibangun."""
        row = tk.Frame(f, bg=S.BG)
        row.pack(fill="x", pady=(0, 10))
        self.wd = {k: tk.StringVar(value=v) for k, v in (
            ("tanggal", (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")), ("cluster", ""),
            ("max_gagal", "2"), ("max_gap", "10"),           # = workable_daily.HAMPIR_MAX_GAGAL / HAMPIR_MAX_GAP×100
            ("sumber", "PMOWS (arsip)"), ("tdd", self.s.get("tdd_faktor", "0.66")))}
        self.wd_pakai_tarik = tk.BooleanVar(value=False)
        ttk.Label(row, text="Sumber KPI").pack(side="left", padx=(0, 4))
        ttk.Combobox(row, textvariable=self.wd["sumber"], values=["PMOWS (arsip)", "PRS (hasil report)"], width=17,
                     state="readonly").pack(side="left")
        ttk.Label(row, text="faktor TDD").pack(side="left", padx=(8, 4))
        ttk.Entry(row, textvariable=self.wd["tdd"], width=5, font=S.F["mono"]).pack(side="left")
        for k, t, w in (("tanggal", "Tanggal (daily)", 11), ("cluster", "Cluster berisi", 18),
                        ("max_gagal", "MARGINAL: maks gagal", 3), ("max_gap", "maks selisih %", 4)):
            ttk.Label(row, text=t).pack(side="left", padx=(12, 4))
            ttk.Entry(row, textvariable=self.wd[k], width=w, font=S.F["mono"]).pack(side="left")
        ttk.Checkbutton(row, text="hanya site di tab Tarik", variable=self.wd_pakai_tarik).pack(side="left", padx=12)
        # F7-2 aturan 13 Okt: band satuan; profil ambang (reviewer = default, spesifikasi 8 Okt = pembanding); Avail stable
        import csv as _csv
        try:
            with open(ROOT / "data" / "workable_daily_ambang.csv", encoding="utf-8-sig", newline="") as fh:
                profil = list(dict.fromkeys(r["profil"].strip() for r in _csv.DictReader(fh)
                                            if (r.get("profil") or "*").strip() != "*"))
        except (OSError, KeyError):
            profil = ["reviewer"]
        self.wd_profil = tk.StringVar(value=self.s.get("workable_profil", "reviewer"))
        ttk.Label(row, text="Profil").pack(side="left", padx=(0, 4))
        ttk.Combobox(row, textvariable=self.wd_profil, values=profil, width=16, state="readonly").pack(side="left")
        self.wd_avail_hari = tk.StringVar(value=self.s.get("avail_hari", "3"))
        ttk.Label(row, text="Avail ≥99% hari").pack(side="left", padx=(8, 4))
        ttk.Entry(row, textvariable=self.wd_avail_hari, width=3, font=S.F["mono"]).pack(side="left", padx=(0, 10))
        ttk.Button(row, text="Hitung", style="Primary.TButton", command=self._workable).pack(side="left")
        ttk.Button(row, text="Ambang…", command=lambda: self._open_path(ROOT / "data" / "workable_daily_ambang.csv")
                   ).pack(side="left", padx=6)
        row2 = tk.Frame(f, bg=S.BG)
        row2.pack(fill="x", pady=(0, 10))
        self.wd_remaining = tk.BooleanVar(value=bool(self.s.get("ssh_tracker")))
        ttk.Checkbutton(row2, text="hanya remaining SSH (SSH Tracker V2) + hygiene & milestone",
                        variable=self.wd_remaining).pack(side="left")
        ttk.Button(row2, text="SSH Tracker…", command=self._ssh_tracker_pick).pack(side="left", padx=8)
        ttk.Button(row2, text="Tingkat hygiene…",
                   command=lambda: self._open_path(ROOT / "data" / "workable_hygiene_tier.csv")).pack(side="left")
        self.wd_l700 = tk.BooleanVar(value=self.s.get("l700_lb") == "1")
        ttk.Checkbutton(row2, text="L700 = LB (menunggu PIC)", variable=self.wd_l700).pack(side="left", padx=(10, 0))
        self.wd_closed = tk.BooleanVar(value=self.s.get("closed_admin", "1") == "1")
        ttk.Checkbutton(row2, text="Closed_ = Admin/Doc", variable=self.wd_closed).pack(side="left", padx=(10, 0))
        ttk.Button(row2, text="Submission Plan…", command=self._plan_pick).pack(side="left", padx=(10, 0))
        ttk.Button(row2, text="TQL remaining SSH", style="Primary.TButton", command=self._workable_tql).pack(side="left", padx=8)
        ttk.Button(row2, text="Salin site tanpa KPI ke tab Tarik", command=self._workable_to_tarik).pack(side="left")
        self.wd_src = tk.Label(row2, text="", bg=S.BG, fg=S.SUB, font=S.F["small"])
        self.wd_src.pack(side="left", padx=8)
        self._ssh_tracker_label()
        stats = tk.Frame(f, bg=S.BG)
        stats.pack(fill="x", pady=(0, 10))
        self.wd_stat = {}
        for k, col in (("PASS / P1", S.OK), ("MARGINAL / P2", S.WARN), ("FAIL / P3", S.ERR), ("HOLD (QPSK/Avail)", S.SUB),
                       ("NO DATA / P4", S.SUB)):
            st = S.Stat(stats, k, col)
            st.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.wd_stat[k] = st
        row3 = tk.Frame(f, bg=S.BG)                      # Excel hasil Hitung (ditulis otomatis ke folder output)
        row3.pack(fill="x", pady=(0, 8))
        ttk.Button(row3, text="Buka Excel", command=self._workable_open).pack(side="left")
        ttk.Button(row3, text="Simpan sebagai…", command=self._workable_save_as).pack(side="left", padx=6)
        ttk.Button(row3, text="Buka folder", command=lambda: self._open_path(Path(self.s["harian_out"]))).pack(side="left")
        ttk.Button(row3, text="Hygiene mentah", command=self._hygiene_mentah).pack(side="left", padx=(12, 0))
        from core import hygiene_mentah as HM                   # F10-6: sumber daftar site hygiene mentah
        self.hm_sumber = tk.StringVar(value=self.s.get("ui", {}).get("hm_sumber", HM.SUMBER_SITE[0]))
        cb = ttk.Combobox(row3, textvariable=self.hm_sumber, values=HM.SUMBER_SITE, state="readonly", width=24)
        cb.pack(side="left", padx=(6, 0))
        cb.bind("<<ComboboxSelected>>", lambda e: self._hm_sumber_pilih())
        self.hm_manual: list[str] = []
        ttk.Checkbutton(row3, text="pecah per cluster", variable=self.tarik_per_cluster).pack(side="left", padx=(6, 0))
        self.wd_file_lbl = tk.Label(row3, text="", bg=S.BG, fg=S.SUB, font=S.F["small"])
        self.wd_file_lbl.pack(side="left", padx=10)
        self.wd_file = None
        self._workable_file(self._workable_latest(), awal=True)
        self.wd_card = card(f, "Prioritas — atas = paling mudah dikejar · klik dua kali: buka di tab SSH")
        self.wd_box = tk.Frame(self.wd_card.body, bg=S.PANEL)
        self.wd_box.pack(fill="both", expand=True)
        self.tv_wd = None

    def _workable(self):
        from core import workable_daily as WD
        v = {k: x.get().strip() for k, x in self.wd.items()}
        try:
            datetime.strptime(v["tanggal"], "%Y-%m-%d")
            mg, mp = int(v["max_gagal"]), float(v["max_gap"]) / 100
            tdd = float(v["tdd"].replace(",", "."))
            if not 0.2 <= tdd <= 1.0:
                raise ValueError
        except ValueError:
            log.warning("Workable: tanggal YYYY-MM-DD, maks gagal bilangan bulat, maks selisih angka (%%), "
                        "faktor TDD 0,2–1,0")
            return
        sites = self.tarik_txt.get("1.0", "end").replace(",", " ").split() if self.wd_pakai_tarik.get() else None
        s, cells, snap = dict(self.s), self.sr_cells, self.tracker_snap
        self.s["tdd_faktor"] = f"{tdd:g}"
        prs = v["sumber"].startswith("PRS")

        remaining = self.wd_remaining.get()
        l700 = bool(self.wd_l700.get())
        self.s["l700_lb"] = "1" if l700 else "0"
        closed = bool(self.wd_closed.get())
        self.s["closed_admin"] = "1" if closed else "0"
        profil = self.wd_profil.get() or "reviewer"
        try:
            n_av = int(self.wd_avail_hari.get())
            if not 1 <= n_av <= 14:
                raise ValueError
        except ValueError:
            log.warning("Workable: 'Avail ≥99% hari' harus bilangan 1–14")
            return
        self.s["workable_profil"], self.s["avail_hari"] = profil, str(n_av)

        def work():          # F7-2: aturan 13 Okt (band satuan, profil, Avail stable) berlaku selama satu run
            with WD.aturan(per_band=True, profil=profil, avail=True, hari=n_av):
                return _work()

        def _work():
            nonlocal cells
            cells = self._peta_store(s, cells)           # F7-14: store bersama tanpa siteref F3 → siteref ingest
            WD.HAMPIR_MAX_GAGAL, WD.HAMPIR_MAX_GAP = mg, mp
            log.info("Workable aturan: %s", WD.aturan_teks())
            av = WD.avail_hari(v["tanggal"], n_av, kpi_root=s["kpi_archive"], archive=s["archive"], peta=cells,
                               utama="PRS" if prs else "PMOWS")
            if prs:          # F7-3: CSV 4G_Workable_Daily (semua tanggal yang ada) memuat L.Cell.Unavail.Dur.Sys
                import pandas as pd
                from core import workable_prs as WP
                fs_av = sorted(Path(s["prs_result"]).glob("*.csv")) if Path(s["prs_result"]).exists() else []
                try:
                    av_w = WP.avail_long(WP.baca(fs_av, None, log=lambda *a: None)) if fs_av else None
                except (runtime.DataTidakAda, runtime.KontrakRusak):
                    av_w = None
                if av_w is not None and len(av_w):
                    av = pd.concat([av_w, av], ignore_index=True).drop_duplicates(["site", "band", "date"])
            av_teks = (f"availability H-1..H-{n_av}: {av['site'].nunique()} site, sumber "
                       + ", ".join(f"{k} {v_}" for k, v_ in av["sumber"].value_counts().items())
                       if len(av) else f"availability H-1..H-{n_av} belum ada di arsip (PRS 4G_KPI_Daily "
                                       f"L.Cell.Unavail.Dur.Sys / PMOWS {WD.NAV_PMOWS}) → Avail belum dinilai, status KPI tidak diturunkan")
            (log.info if len(av) else log.warning)("Workable %s", av_teks)
            df_prs = ssh_semua = None
            if prs:
                from core import workable_prs as WP
                fs = sorted(Path(s["prs_result"]).glob("*.csv")) if Path(s["prs_result"]).exists() else []
                if not fs:
                    raise runtime.DataTidakAda("belum ada hasil report PRS 4G Workable Daily — masukkan CSV Query Result "
                                               "(IP69 & IP197) lewat tab Data")
                df_prs = WP.baca(fs, v["tanggal"], log=log.info)
                log.info("PRS %s: %d cell, %d site dari %d berkas · faktor TDD %g", v["tanggal"], df_prs["cell"].nunique(),
                         df_prs["site"].nunique(), len(fs), tdd)
                # F9-1: cell down (semua counter 0 & PRB.DL.Avail = 0) per cell per hari, jendela H-1..H-n (n = hari Avail)
                import pandas as pd
                df_semua = WP.baca(fs, None, log=lambda *a: None)
                t_1 = pd.Timestamp(v["tanggal"])
                jendela = df_semua[(df_semua["date"] > t_1 - pd.Timedelta(days=n_av)) & (df_semua["date"] <= t_1)]
                from core import arsip_kpi as A                       # F9-2: simpan ke arsip (source=PRS, grain 1d)
                n_baru = 0
                for f in fs:
                    try:
                        n_baru += A.ingest_csv(f, s["kpi_archive"], log=lambda *a: None).get("status") == "masuk"
                    except runtime.KontrakRusak as e:
                        log.info("arsip KPI: %s dilewati — %s", f.name, str(e).split(": ", 1)[-1])
                if n_baru:
                    log.info("arsip KPI: %d CSV Workable baru disimpan (source=PRS, 4G 1d)", n_baru)
                kecuali = WP.pengecualian_band()
                cd = WP.ringkas_cell_down(df_prs, jendela, v["tanggal"], kecuali)
                cd["pengecualian"] = kecuali
                try:                                                 # F9-5: Avail dari Unavail vs deteksi cell down
                    amb_av = WD.load_ambang(avail=True)[("Avail", "*")].nilai
                except Exception:  # noqa: BLE001 — ambang tidak terbaca → 99% (aturan PIC)
                    amb_av = 99.0
                cd["banding"] = WP.banding_avail(jendela, v["tanggal"], amb_av, kecuali)
                bd = cd["banding"]
                if bd["ada"]:
                    (log.warning if len(bd["sheet"]) else log.info)(
                        "Avail (Unavail.Dur.Sys) vs cell down: %d/%d site sama, %d beda — %s", bd["n_sama"], bd["n_site"],
                        len(bd["sheet"]), ", ".join(f"{k} {n}" for k, n in bd["sebab"].items()) or "-")
                else:
                    log.info("Avail vs cell down: CSV tanpa kolom L.Cell.Unavail.Dur.Sys (template lama) — banding dilewati; "
                             "impor ulang template 4G_Workable_Daily baru di PRS")
                tg_csv = sorted(df_semua["date"].dt.strftime("%Y-%m-%d").unique())
            else:
                cd, tg_csv = None, []
            ssh = None
            if remaining:
                from core import ssh_tracker as ST
                if not s.get("ssh_tracker"):
                    raise runtime.DataTidakAda("pilih berkas SSH Tracker / remaining SSH dulu (tombol SSH Tracker…)")
                ssh, when = ST.read(s["ssh_tracker"])
                log.info("SSH Tracker %s: %d baris (%s)", Path(s["ssh_tracker"]).name, len(ssh), when)
                ssh_semua = ssh                      # untuk pembanding Submission Plan (tanpa saring cluster)
                if v["cluster"]:
                    ssh = ssh[ssh["Cluster Name"].astype(str).str.contains(v["cluster"], case=False, na=False)]
            ss = self._expand_sites(sites, cells) if (sites and not remaining) else None

            def hitung(opsi_l700, lg):
                from core import ssh_tracker as STK
                WD.L700_LB = opsi_l700
                STK.CLOSED_ADMIN = closed
                try:
                    pb_prs = sumber = None
                    if prs:
                        pb_prs = WP.per_band(df_prs, tdd, log=lg)
                        sumber = WP.ringkas(df_prs, pb_prs, v["tanggal"], tdd, semua=df_semua)
                    if remaining:      # PMOWS: store bersama dulu (F6 A1), arsip lama cadangan selama transisi
                        h, pb, tgl = WD.run_remaining(Path(s["archive"]), ssh, v["tanggal"], snap, log=lg, per_band=pb_prs,
                                                      kpi_root=s["kpi_archive"], peta=cells, avail=av, cell_down=cd)
                    else:
                        h, pb, tgl = WD.run(Path(s["archive"]), v["tanggal"], ss, v["cluster"] or None, snap, log=lg,
                                            per_band=pb_prs, kpi_root=s["kpi_archive"], peta=cells, avail=av, cell_down=cd)
                    return h, pb, tgl, sumber
                finally:
                    WD.L700_LB = False
                    STK.CLOSED_ADMIN = True
            hasil, pb, tgl, sumber = hitung(l700, log.info)
            amb_akt = WD.baris_ambang()
            sumber = (sumber or []) + [
                ("Aturan", f"{WD.aturan_teks()} — PIC 13 Okt: penilaian per band satuan (bukan LB/MB/HB); profil "
                           f"'{WD.PROFIL}' ({', '.join(sorted({r['sumber'] for r in amb_akt if r.get('sumber')}))}); "
                           "Rank2 >20 semua band = ASUMSI (PIC tidak menyebut band)"),
                ("Pembanding", hasil.attrs.get("pembanding", "-")),
                ("Avail stable", av_teks + f"; ambang ≥99% per band H-1..H-{n_av} (PIC 13 Okt), ada hari <99% → HOLD (Avail); data < n hari → belum dinilai (status tidak diturunkan); "
                                           f"PMOWS memakai {WD.NAV_PMOWS} (= Sys saja, setara counter PRS)")]
            if hasil.attrs.get("pembanding"):
                log.info("Workable %s", hasil.attrs["pembanding"])
            if hasil.attrs.get("hygiene_sumber"):
                sumber = (sumber or []) + [("Hygiene", "SSH Tracker " + hasil.attrs["hygiene_sumber"])]
            # multi-hari: KPI Status H-1..H-3 + PASS streak + Stabil (arsip KPI, cadangan CSV PRS; hari kosong = NO DATA).
            # Riwayat = penilaian KPI hari itu TANPA syarat Avail (Avail punya kolom sendiri per hari)
            amb = WD.load_ambang(avail=False)
            sites_h = set(hasil["Site"].astype(str))

            def status_hari(d):
                import pandas as pd
                with WD.aturan(avail=False, l700=l700):
                    return _status_hari(d, pd)

            def _status_hari(d, pd):
                try:
                    if prs:
                        try:
                            dd = WP.baca_arsip(s["kpi_archive"], d)
                        except runtime.DataTidakAda:
                            dd = WP.baca(fs, d, log=lambda *a: None)
                        pbd = WP.per_band(dd[dd["site"].isin(sites_h)], tdd, log=lambda *a: None)
                        hd = WD.nilai_site(pbd, amb) if len(pbd) else pd.DataFrame(columns=["Site", "Status"])
                    else:
                        hd, _, _ = WD.run(Path(s["archive"]), d, sorted(sites_h), None, None, log=lambda *a: None,
                                          kpi_root=s["kpi_archive"], peta=cells)
                    return hd.set_index("Site")["Status"].astype(str).to_dict()
                except runtime.DataTidakAda:
                    return None
            hasil = WD.riwayat_status(hasil, tgl, status_hari)
            tg = hasil.attrs.get("riwayat_tanggal", [])
            n_st = int(hasil["Stabil"].eq("ya").sum())
            log.info("Workable multi-hari: H-1 %s · H-2 %s · H-3 %s · %d site Stabil (PASS ≥3 hari)", *(tg + ["?"] * 3)[:3], n_st)
            sumber = (sumber or []) + [("Multi-hari", f"KPI Status H-1 = {tg[0] if tg else tgl}, H-2 = {tg[1] if len(tg) > 1 else '?'}, "
                                                      f"H-3 = {tg[2] if len(tg) > 2 else '?'}; PASS streak dihitung s/d 7 hari; "
                                                      "Stabil = PASS ≥ 3 hari berturut-turut; hari tanpa data = NO DATA; "
                                                      "H-1/H-2/H-3 = penilaian KPI hari itu saja tanpa syarat Avail; HOLD (Avail) hanya di KPI Status utama + Priority")]
            # dampak opsi L700 = LB: hitung ulang dengan opsi dibalik (diam), tampilkan site yang statusnya berubah
            try:
                alt = hitung(not l700, lambda *a: None)[0]
                beda = WD.beda_status(alt, hasil) if l700 else WD.beda_status(hasil, alt)   # selalu (OFF, ON)
                kol = [c for c in beda.columns if c.endswith(" OFF") or c.endswith(" ON")]
                lab = lambda x: (WD.LABEL_KELAS.get(x) or WD.LABEL_KPI.get(x) or str(x)).split(" · ")[0]
                contoh = "; ".join(f"{r['Site']} {lab(r[kol[0]])}→{lab(r[kol[1]])}" for _, r in beda.head(8).iterrows())
                teks = (f"L700 = LB {'ON' if l700 else 'OFF'} · bila {'OFF' if l700 else 'ON'}: {len(beda)} site berubah status"
                        + (f" ({contoh}{' …' if len(beda) > 8 else ''})" if len(beda) else ""))
                (log.warning if len(beda) else log.info)("Workable %s", teks)
                sumber = (sumber or []) + [("L700 = LB", teks + " — keputusan PIC belum ada; default OFF")]
            except runtime.DataTidakAda:
                pass
            nama = (f"Workable_{'Remaining_SSH' if remaining else 'Daily'}_{tgl}_{'PRS' if prs else 'PMOWS'}"
                    f"{'_L700LB' if l700 else ''}_{datetime.now():%H%M%S}.xlsx")
            if prs:
                with WD.aturan(l700=l700):
                    hasil = WP.tdd_sensitif(df_prs, hasil, avail=av, tanggal=tgl)
                n_s = int(hasil["SE HB TDD-sensitive"].eq("ya").sum())
                if n_s:
                    log.warning("%d site berubah status bila faktor TDD 0,60/0,75 (kolom 'SE HB TDD-sensitive') — faktor "
                                "%g masih perkiraan sampai uji kesetaraan PMOWS (G4.21)", n_s, tdd)
            hasil["Sumber"] = "PRS" if prs else "PMOWS"
            ekstra = None
            if cd is not None:                                       # F9-1: sheet Cell down (site, band, cell, tanggal)
                lembar_cd = cd["sheet"][cd["sheet"]["Site"].isin(set(hasil["Site"].astype(str)))]
                ekstra = [("Cell down", lembar_cd)]
                bd = cd.get("banding") or {}
                if bd.get("ada") and ssh_semua is not None:          # F10-4: alarm SA dari SSH tracker (Detail Hygiene)
                    try:
                        from core import ssh_tracker as ST
                        bd = WP.tambah_alarm(bd, WP.alarm_tracker(ssh_semua, ST.site_final(ssh_semua, snap)))
                    except Exception as e:  # noqa: BLE001 — kolom alarm pelengkap
                        log.info("Avail vs cell down: kolom alarm SSH tracker tidak terisi — %s", e)
                        bd = WP.tambah_alarm(bd, WP.alarm_tracker(ssh_semua))
                if bd.get("ada"):
                    ekstra.append(("Avail vs cell down", bd["sheet"][bd["sheet"]["Site"].isin(set(hasil["Site"].astype(str)))]))
                    sumber = (sumber or []) + [("Avail vs cell down", f"{bd['n_sama']}/{bd['n_site']} site status sama; beda: "
                                                + (", ".join(f"{k} {n}" for k, n in bd["sebab"].items()) or "-")
                                                + f". {WP.SEBAB_SYS0} = cell down tapi Unavail.Dur.Sys ≈ 0 s (lock operator, cell "
                                                "tidak ter-setup, atau hardware — lihat kolom 'Alarm SSH tracker'); "
                                                "sistem = Avail < ambang tanpa cell down (mati sebagian hari); Pola site-wide "
                                                "(power/TX) = semua band turun % sama di hari yang sama")]
                    # F9-7/F10-4: calon pengecualian band (Unavail.Sys = 0) — siap salin, TIDAK ditulis otomatis (menunggu PIC)
                    lk = bd["lock"][bd["lock"]["site"].isin(set(hasil["Site"].astype(str)))]
                    baris = WP.baris_pengecualian(lk)
                    if baris:
                        n_p = int(lk["persisten"].sum())
                        log.warning("Unavail.Sys = 0 (cell down + Unavail.Dur.Sys = 0): %d band di %d site (%d persisten) — calon "
                                    "data/workable_band_pengecualian.csv, lihat sheet Source; tidak ditulis otomatis",
                                    len(lk), lk["site"].nunique(), n_p)
                        sumber = sumber + [("Unavail.Sys = 0 → pengecualian?",
                                            f"{len(lk)} band di {lk['site'].nunique()} site ({n_p} persisten semua hari, di atas). "
                                            "Salin baris yang dikonfirmasi PIC ke data/workable_band_pengecualian.csv "
                                            "(kepala: site,band,alasan) — app TIDAK menulis otomatis. 'sementara … site-wide' "
                                            "= seluruh site mati hari itu, kemungkinan bukan lock band; alasan memuat alarm SSH tracker bila ada (hardware → bukan pengecualian)")] + \
                            [("", b) for b in baris]
                d0, d1, nh = cd["rentang"]
                kcd = WD.kol_cell_down(cd["rentang"][2])
                n_cd = int(hasil[kcd].notna().sum()) if kcd in hasil else 0
                sumber = (sumber or []) + [
                    ("Cell down", f"cell dengan Integrity terisi, L.ChMeas.PRB.DL.Avail = 0 dan SEMUA counter = 0 = cell tidak "
                                  f"melayani sepanjang hari (bukan data hilang) → ≥1 cell down di H-1..H-{nh} = HOLD (Avail) "
                                  f"(konsisten dengan Avail ≥99% H-1..H-3), Avail 'N · cell down H-x (PRB.Avail=0)'. {n_cd} site; "
                                  f"{len(lembar_cd)} cell di sheet 'Cell down' "
                                  f"(jendela {d0} s/d {d1}, {nh} hari). 'KPI Status band aktif' = penilaian KPI dari band hidup "
                                  "saja. L.Cell.Unavail.Dur.Sys tidak menangkap lock manual, jadi deteksi ini tetap jalan. "
                                  "Band yang sengaja dimatikan: data/workable_band_pengecualian.csv"),
                    ("NO DATA", "hanya bila site/cell tidak ada di CSV PRS (catatan 'tidak ada di CSV PRS — cek objek NE')")]
            if s.get("submission_plan") and Path(s["submission_plan"]).exists():   # F6 D: sheet untuk plan + beda plan vs app
                from core import ssh_tracker as ST, submission_plan as SP
                try:
                    plan, pinfo = SP.baca(s["submission_plan"])
                    eng = WD.engineering(hasil)
                    rem = None
                    if ssh_semua is not None:
                        rem = ST.remaining(ssh_semua)
                        rem = rem.assign(Site=ST.site_final(rem, snap))
                    b = SP.bandingkan(plan, rem, snap, eng)
                    u = SP.untuk_plan(plan, eng)
                    ekstra = (ekstra or []) + [("Untuk Submission Plan", u), ("Beda plan vs app", b)]
                    nb = int(b["Beda"].ne("").sum())
                    teks = (f"{pinfo['berkas']}: {len(plan)} site; di remaining SSH "
                            f"{(b['Di remaining SSH'] == 'ya').sum()}/{len(plan)}, di Master Tracker "
                            f"{(b['Di Master Tracker'] == 'ya').sum()}/{len(plan)}, tidak ada di hasil Workable "
                            f"{u['Catatan'].ne('').sum()}; {nb} site beda plan vs app (sheet 'Beda plan vs app')")
                    (log.warning if nb else log.info)("Submission Plan %s", teks)
                    sumber = (sumber or []) + [("Submission Plan", teks)]
                except (runtime.KontrakRusak, runtime.DataTidakAda) as e:
                    log.warning("Submission Plan dilewati: %s", e)
            out = WD.write(hasil, pb, tgl, Path(s["harian_out"]) / nama, sumber=sumber, ekstra=ekstra)
            log.info("Workable Daily → %s", out)
            return hasil, out
        self.job("workable", work, lambda r: (self._workable_show(r[0]), self._workable_file(r[1])))

    # ── Excel hasil Workable ────────────────────────────────────────────
    def _workable_latest(self) -> Path | None:
        d = Path(self.s["harian_out"])
        xs = sorted(d.glob("Workable_*.xlsx"), key=lambda p: p.stat().st_mtime) if d.exists() else []
        return xs[-1] if xs else None

    def _workable_file(self, p, awal=False):
        self.wd_file = p
        if p is None:
            self.wd_file_lbl.configure(text="Excel: belum ada — tekan Hitung (hasil ditulis otomatis ke folder output)")
            return
        when = datetime.fromtimestamp(p.stat().st_mtime).strftime("%d %b %H:%M") if p.exists() else "?"
        self.wd_file_lbl.configure(text=f"Excel{' terakhir' if awal else ''}: {p.name} ({when}) · {p.parent}")

    def _workable_open(self):
        p = self.wd_file if self.wd_file and self.wd_file.exists() else self._workable_latest()
        if p is None:
            log.warning("belum ada Excel Workable — tekan Hitung dulu (hasil ditulis otomatis ke %s)", self.s["harian_out"])
            return
        try:
            os.startfile(str(p))  # type: ignore[attr-defined]
        except (AttributeError, OSError) as e:
            log.warning("tidak bisa membuka %s: %s", p.name, e)

    def _workable_save_as(self):
        import shutil
        p = self.wd_file if self.wd_file and self.wd_file.exists() else self._workable_latest()
        if p is None:
            log.warning("belum ada Excel Workable — tekan Hitung dulu")
            return
        dst = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=p.name,
                                           filetypes=[("Excel", "*.xlsx")])
        if not dst:
            return
        try:
            shutil.copyfile(p, dst)
            log.info("Workable → disalin ke %s", dst)
        except PermissionError:
            log.warning("%s sedang dibuka (mis. di Excel) — tutup dulu lalu ulangi", Path(dst).name)
        except OSError as e:
            log.warning("gagal menyalin ke %s: %s", dst, e)

    def _workable_show(self, df):
        import pandas as pd
        from core import workable_daily as WD
        kol = "Tingkat" if "Tingkat" in df.columns else "Status"
        alias = {"PASS / P1": ("Workable", "Mudah"), "MARGINAL / P2": ("Hampir", "Sedang"), "FAIL / P3": ("Sulit",),
                 "HOLD (QPSK/Avail)": ("Jangan submit", "Tidak stabil"), "NO DATA / P4": ("Data kurang", "KPI belum ada")}
        for k, st in self.wd_stat.items():
            n = int(df[kol].isin(alias[k]).sum())
            st.set(f"{n:,}".replace(",", "."), f"{n / len(df) * 100:.0f}% baris" if len(df) else "")
        self.wd_last = df                                # label internal (dipakai _workable_to_tarik)
        df = WD.engineering(df)
        for w in self.wd_box.winfo_children():
            w.destroy()
        cols = list(df.columns)
        kol_tag = "Priority Class" if "Priority Class" in cols else "KPI Status"
        widths = {c: 70 for c in cols}
        widths.update({"Priority Class": 150, "ID SSH": 130, "Zone": 85, "PLO": 120, "Milestone": 220, "Hygiene Class": 95,
                       "Issue Subcategory": 220, "KPI Status": 95, "OWS Remark L1": 380, "MOCN Date": 90,
                       "Rank": 50, "Tech": 50, "Site": 145, "Cluster": 200, "Band": 90, "Cell": 50,
                       "# KPI Fail": 75, "Total Gap %": 85, "Failed KPI (value vs threshold)": 440, "QPSK Hold": 280,
                       "Missing KPI": 160, "MOCN Status": 105, "Keep/Drop": 90, "Partners": 90, "KPI Source": 75,
                       "KPI Status @TDD 0.60": 130, "KPI Status @TDD 0.75": 130, "SE HB TDD-sensitive": 120})
        a, self.tv_wd = tree(self.wd_box, tuple(cols), widths, 16)
        a.pack(fill="both", expand=True)
        warna = {"#067647": ("PASS", WD.LABEL_KELAS["Mudah"]), "#B54708": ("MARGINAL", WD.LABEL_KELAS["Sedang"]),
                 "#B42318": ("FAIL", WD.LABEL_KELAS["Sulit"]),
                 "#667085": ("HOLD (QPSK)", WD.LABEL_KELAS["Jangan submit"], "HOLD (Avail)", WD.LABEL_KELAS["Tidak stabil"]),
                 "#8E99A8": ("NO DATA", WD.LABEL_KELAS["KPI belum ada"])}
        for c, ks in warna.items():
            for k in ks:
                self.tv_wd.tag_configure(k, foreground=c)
        for r in df[cols].itertuples(index=False):
            self.tv_wd.insert("", "end", values=["" if (x is None or (not isinstance(x, str) and pd.isna(x))) else x for x in r],
                              tags=(r[cols.index(kol_tag)],))
        self.tv_wd.bind("<Double-1>", self._workable_pick)
        self.wd_card.title.configure(text=f"Prioritas — {len(df)} site×tech · atas = paling mudah dikejar · "
                                          "klik dua kali: buka di tab SSH")

    def _ssh_tracker_label(self):
        p, q = self.s.get("ssh_tracker"), self.s.get("submission_plan")
        self.wd_src.configure(text=(f"SSH Tracker: {Path(p).name}" if p else "SSH Tracker belum dipilih (atau masukkan lewat tab Data)")
                              + (f" · Plan: {Path(q).name}" if q else ""))

    def _plan_pick(self):
        """Submission Plan: dibaca di thread (calamine), hasilnya dicek & dicatat; disimpan di settings."""
        p = self.pick("submission_plan", types=[("Excel", "*.xlsx *.xlsm"), ("Semua", "*.*")])
        if p:
            self._ssh_tracker_label()
            self._plan_load(p)

    def _plan_load(self, p, isi_tarik=False):
        from core import submission_plan as SP

        def work():
            plan, info = SP.baca(p)
            ncl = plan["Cluster Name"].replace("", None).nunique() if "Cluster Name" in plan else 0
            log.info("Submission Plan %s (sheet %s): %d site, %d cluster · %s · kolom dari nama kepala: %s",
                     info["berkas"], info["sheet"], len(plan), ncl, info["prio_terbaru"] or "tanpa kolom Prio",
                     ", ".join(f"{k}={v}" for k, v in info["peta_kolom"].items() if k != v) or "semua nama baku")
            return plan

        def fin(plan):
            self.plan = plan
            if isi_tarik:
                self.tarik_txt.delete("1.0", "end")
                self.tarik_txt.insert("1.0", "\n".join(plan["Site ID XL"]))
                log.info("tab Tarik ← %d site dari Submission Plan (urutan plan)", len(plan))
        self.job("submission plan", work, fin)

    def _plan_map(self, s) -> dict:
        """{Site ID XL: Cluster Name} dari Submission Plan (dipanggil di thread kerja); {} bila tidak ada plan."""
        q = s.get("submission_plan")
        if not q or not Path(q).exists():
            return {}
        from core import submission_plan as SP
        try:
            return SP.site_cluster(SP.baca(q)[0])
        except runtime.KontrakRusak as e:
            log.warning("Submission Plan tidak terbaca (%s) — cluster dari siteref", e)
            return {}

    def _sites_plan_atau_tarik(self):
        """{site: cluster} dari Submission Plan (dibaca di thread pemanggil), cadangan daftar tab Tarik (cluster dari
        siteref). → (dict, keterangan sumber)."""
        from core import submission_plan as SP
        q = self.s.get("submission_plan")
        if q and Path(q).exists():
            plan, info = SP.baca(q)
            return SP.site_cluster(plan), f"Submission Plan {info['berkas']} ({len(plan)} site)"
        toks = [x for x in self._tarik_text.replace(",", " ").split() if x]
        return {x: "" for x in toks}, f"daftar tab Tarik ({len(toks)} site)"

    def _hm_sumber_pilih(self):
        from core import hygiene_mentah as HM
        self.s.setdefault("ui", {})["hm_sumber"] = self.hm_sumber.get()
        save_settings(self.s)
        if self.hm_sumber.get() != HM.SUMBER_SITE[3]:
            return
        w = tk.Toplevel(self)                                   # daftar manual: satu site per baris / dipisah koma-spasi
        w.title("Hygiene mentah — daftar site manual")
        tx = tk.Text(w, width=40, height=18, font=S.F["mono"])
        tx.pack(fill="both", expand=True, padx=8, pady=8)
        tx.insert("1.0", "\n".join(self.hm_manual))

        def ok():
            self.hm_manual = [x for x in tx.get("1.0", "end").replace(",", " ").split() if x]
            log.info("hygiene mentah: daftar manual %d site", len(self.hm_manual))
            w.destroy()
        ttk.Button(w, text="Pakai", style="Primary.TButton", command=ok).pack(pady=(0, 8))

    def _hygiene_mentah(self):
        from core import hygiene_mentah as HM
        tgl = self.wd["tanggal"].get().strip()
        try:
            datetime.strptime(tgl, "%Y-%m-%d")
        except ValueError:
            log.warning("Hygiene mentah: isi Tanggal (YYYY-MM-DD) di tab Workable")
            return
        s, cells, snap = dict(self.s), self.sr_cells, self.tracker_snap
        self._tarik_text = self.tarik_txt.get("1.0", "end")
        pecah = bool(self.tarik_per_cluster.get())
        sumber, manual, wfile = self.hm_sumber.get(), list(self.hm_manual), self._workable_latest()

        def work():
            # F10-6: default = remaining SSH yang sama dengan Workable (tracker aktif), urut Priority; konteks dari Workable
            konteks = HM.konteks_workable(wfile) if wfile else None
            rem = None
            if sumber == HM.SUMBER_SITE[0] and (konteks is None or not len(konteks)) and s.get("ssh_tracker") \
                    and Path(s["ssh_tracker"]).exists():
                from core import ssh_tracker as ST
                rem = ST.remaining(ST.read(s["ssh_tracker"])[0])
                try:
                    rem = rem.assign(Site=ST.site_final(rem, snap))
                except Exception:  # noqa: BLE001 — tanpa Master Tracker: ID apa adanya
                    pass
            plan = self._plan_map(s) if sumber == HM.SUMBER_SITE[2] else None
            tarik = [x for x in self._tarik_text.replace(",", " ").split() if x]
            sc, ket = HM.daftar_site(sumber, konteks, rem, tarik, plan, manual)
            if not sc:
                raise runtime.DataTidakAda(f"hygiene mentah: daftar site kosong — {ket}")
            log.info("hygiene mentah %s: daftar site = %s · %d site%s", tgl, ket, len(sc),
                     f" · konteks Priority/KPI/Hygiene dari {wfile.name}" if konteks is not None and len(konteks) else "")
            from core import kpi_trend as K
            cfg = K.cfg_dari_pengaturan(s)                   # F10-5: ambang & opsi dari Pengaturan (kt_*)
            log.info("hygiene mentah: mesin hitung RNO_KPI_Trend v%s · TA bobot %s, %% > %g km, P90 %s · ASM %s > %g dB "
                     "(abaikan ≤ %g dBm) · NI 5G > %g dBm", K.VERSION, cfg.ta_weight, cfg.ta_far_km,
                     "ya" if cfg.ta_p90 else "tidak", cfg.asm_method, cfg.asm_thr, cfg.asm_ignore_below, cfg.nr_ni_max)
            ssh_df = None                                    # F10-9: sheet 'ASM vs tracker' (Issue Subcategory 06.x)
            if s.get("ssh_tracker") and Path(s["ssh_tracker"]).exists():
                from core import ssh_tracker as ST
                ssh_df = ST.read(s["ssh_tracker"])[0]
                try:
                    ssh_df = ssh_df.assign(Site=ST.site_final(ssh_df, snap))
                except Exception:  # noqa: BLE001 — tanpa Master Tracker: kolom ID apa adanya
                    pass
            else:
                log.info("hygiene mentah: SSH tracker belum dipilih — sheet 'ASM vs tracker' dilewati")
            files, tanpa = HM.ekspor(s["kpi_archive"], tgl, tgl, sc, Path(s["harian_out"]) / "hygiene_mentah" / tgl,
                                     peta=cells, log=log.info, pecah=pecah, cfg=cfg, konteks=konteks,
                                     wholenet=s.get("wholenet"), ssh=ssh_df)
            tb = tanpa[(tanpa["Tanpa data"] == 0) & (tanpa["Sebab"] != "")]
            if len(tb):                                       # F10-8: tidak punya 4G/5G (whole-network) ≠ data kurang
                log.info("hygiene mentah: %d site tidak punya sebagian teknologi (whole-network) — %s", len(tb),
                         " · ".join(f"{k}: {v}" for k, v in tb["Sebab"].value_counts().items()))
            n0 = tanpa[tanpa["Tanpa data"] > 0]
            if len(n0):
                log.warning("hygiene mentah: %d dari %d site data kurang (punya teknologi tapi tidak ada di tarikan) — %s "
                            "(sheet 'Site tanpa data')",
                            len(n0), len(tanpa), " · ".join(f"{k}: {v}" for k, v in n0["Sebab"].value_counts().items()))
                for _, r in n0.head(15).iterrows():
                    log.info("  tanpa data %s: %s", r["Tower ID"], r["Sebab"])
                if len(n0) > 15:
                    log.info("  … %d site lagi di sheet 'Site tanpa data'", len(n0) - 15)
            return files
        self.job("hygiene mentah", work,
                 lambda fs: fs and self._open_path(fs[0].parent))

    def _plan_ke_tarik(self):
        if not self.s.get("submission_plan"):
            self._plan_pick()
            return
        self._plan_load(self.s["submission_plan"], isi_tarik=True)

    def _ssh_tracker_pick(self):
        p = self.pick("ssh_tracker", types=[("Excel", "*.xlsx *.xlsm"), ("Semua", "*.*")])
        if p:
            self.wd_remaining.set(True)
            self._ssh_tracker_label()
            self._ssh_tracker_match(p)

    def _ssh_tracker_match(self, p):
        """Master Tracker tanggal berapa yang sesuai dengan isi SSH Tracker (status & tanggal MOCN)."""
        from core import ssh_tracker as ST, tracker_snapshot as T
        store = Path(self.s["tracker_store"])

        def work():
            import re as _re
            import pandas as pd
            ssh, when = ST.read(p)
            rem = ST.remaining(ssh)
            log.info("SSH Tracker %s: %d site, %d remaining (MOCN Done, milestone belum lulus) · %s",
                     Path(p).name, len(ssh), len(rem), when)
            # bandingkan dengan versi sebelumnya yang pernah dimuat (disimpan di state/ssh_tracker)
            sd = STATE / "ssh_tracker"
            sd.mkdir(parents=True, exist_ok=True)
            m = _re.search(r"(\d{4}-\d{2}-\d{2} \d{2}:\d{2})", when)
            stamp = (m.group(1) if m else datetime.fromtimestamp(Path(p).stat().st_mtime).strftime("%Y-%m-%d %H:%M"))
            stamp = stamp.replace(":", "").replace(" ", "_")
            lama = sorted(x for x in sd.glob("ssh_*.parquet") if x.stem < f"ssh_{stamp}")
            ssh.astype("string").to_parquet(sd / f"ssh_{stamp}.parquet", index=False)
            if lama:
                d = ST.diff(pd.read_parquet(lama[-1]), ssh)
                log.info("vs versi %s: remaining %d → %d · keluar %d · masuk %d · milestone berubah %d · issue berubah %d",
                         lama[-1].stem[4:], d["lama"], d["baru"], len(d["keluar"]), len(d["masuk"]), len(d["milestone"]),
                         len(d["issue"]))
                for x, a, b in d["keluar"]:
                    log.info("  keluar  %s: %s → %s", x, a, b)
                for x, a, b in d["masuk"]:
                    log.warning("  masuk   %s: %s → %s", x, a, b)
                for x, a, b in d["milestone"]:
                    log.info("  milestone %s: %s → %s", x, a, b)
                for x, a, b in d["issue"]:
                    log.info("  issue   %s: %s → %s", x, a, b)
            snaps = T.snapshots(store) if store.exists() else []
            if not snaps:
                log.warning("belum ada snapshot Master Tracker tersimpan untuk dicocokkan")
                return
            for r in ST.tracker_match(ssh, snaps)[:3]:
                log.info("  cocok dengan Master Tracker %s: %d site sama, beda status MOCN %d, beda tanggal MOCN %d",
                         r["snapshot"], r["site"], r["beda_status"], r["beda_tanggal"])
        self.job("cek SSH tracker", work)

    def _workable_tql(self):
        """Langsung dari SSH Tracker: site remaining yang BELUM punya KPI daily di arsip pada tanggal di atas →
        tab Tarik → TQL. Tidak perlu Hitung dulu."""
        from core import ssh_tracker as ST, workable_daily as WD
        p, tgl, snap = self.s.get("ssh_tracker"), self.wd["tanggal"].get().strip(), self.tracker_snap
        if not p:
            log.warning("pilih berkas remaining SSH dulu (tombol SSH Tracker… atau lewat tab Data)")
            return
        arch, kpi, cells = Path(self.s["archive"]), self.s.get("kpi_archive"), self.sr_cells

        def work():
            ssh, when = ST.read(p)
            rem = ST.remaining(ssh)
            sites = list(dict.fromkeys(ST.site_final(rem, snap)))
            ada, asal = WD.site_ber_kpi(arch, tgl, kpi, cells)      # F7-10: store bersama dulu, arsip lama cadangan
            log.info("cek KPI %s dari %s", tgl, asal)
            perlu = [x for x in sites if x not in ada]
            zona = rem.assign(S=ST.site_final(rem, snap)).set_index("S")["Zone"].to_dict()
            hit = {}
            for x in perlu:
                hit[zona.get(x, "?")] = hit.get(zona.get(x, "?"), 0) + 1
            log.info("remaining SSH %s: %d site; sudah ada KPI %s: %d; perlu ditarik: %d (%s)", Path(p).name, len(sites), tgl,
                     len(sites) - len(perlu), len(perlu), ", ".join(f"{k} {v}" for k, v in hit.items()))
            log.info("tarik: PMOWS 4G XL Daily (+ 4G SF Daily hanya bila blok 4G SF di TQL tidak kosong), level cell, %s 00:00–23:59", tgl)
            if snap is None:
                log.warning("Master Tracker belum dimuat — ID lama SF (ZBGR_/ZJKT_) tidak dipetakan ke Site ID Final")
            return perlu

        def fin(perlu):
            if not perlu:
                log.info("tidak ada yang perlu ditarik untuk %s", tgl)
                return
            self.tarik_txt.delete("1.0", "end")
            self.tarik_txt.insert("1.0", "\n".join(perlu))
            self.bar.select("Tarik")
            self._tql()
        self.job("tql remaining", work, fin)

    def _workable_to_tarik(self):
        df = getattr(self, "wd_last", None)
        if df is None or "Tingkat" not in df.columns:
            log.warning("hitung dulu dengan 'hanya remaining SSH'")
            return
        sites = list(df.loc[df["Tingkat"] == "KPI belum ada", "Site"].dropna().unique())
        self.tarik_txt.delete("1.0", "end")
        self.tarik_txt.insert("1.0", "\n".join(sites))
        self.bar.select("Tarik")
        log.info("%d site tanpa KPI disalin ke tab Tarik — Buat TQL, tarik PMOWS daily 4G XL & SF, masukkan di tab Data", len(sites))

    def _workable_pick(self, _e=None):
        sel = self.tv_wd.selection()
        if not sel:
            return
        cols = list(self.tv_wd["columns"])
        vals = self.tv_wd.item(sel[0], "values")
        site, tech = vals[cols.index("Site")], vals[cols.index("Tech")]
        self.ssh["site"].set(site)
        self.ssh["tech"].set(f"4G_{tech}")
        self.bar.select("SSH")
        log.info("Workable → SSH: %s (%s) — isi Before/After lalu Buat draf", site, tech)

    # ── KPI (Monitor) ───────────────────────────────────────────────────
    def _tab_kpi(self, f):
        row = tk.Frame(f, bg=S.BG)
        row.pack(fill="x", pady=(0, 10))
        ttk.Button(row, text="SSV 5G…", command=lambda: self.pick("ssv5g")).pack(side="left")
        ttk.Label(row, text="Tower").pack(side="left", padx=(12, 4))
        self.m_tower = tk.StringVar(value="")
        ttk.Entry(row, textvariable=self.m_tower, width=40, font=S.F["mono"]).pack(side="left")
        self.m_start, self.m_end = tk.StringVar(value=(datetime.now() - timedelta(days=3)).strftime("%Y-%m-%d")), \
            tk.StringVar(value=(datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d"))
        for t, v in (("Mulai", self.m_start), ("Selesai", self.m_end)):
            ttk.Label(row, text=t).pack(side="left", padx=(12, 4))
            ttk.Entry(row, textvariable=v, width=11, font=S.F["mono"]).pack(side="left")
        ttk.Button(row, text="Evaluasi SSH 5G", style="Primary.TButton", command=self._monitor_5g).pack(side="left", padx=(12, 6))
        ttk.Button(row, text="Cek hygiene…", command=self._monitor_hyg).pack(side="left")
        ttk.Button(row, text="Cek TA…", command=self._monitor_ta).pack(side="left", padx=6)
        ttk.Button(row, text="KPI PRS dari arsip", command=self._kpi_prs).pack(side="left")
        c = card(f, "Monitor — cek terhadap target resmi (SSV / Hygiene)")
        a, self.tv_mon = tree(c.body, ("objek", "kpi", "nilai", "target", "arah", "jenis data", "status", "alasan", "sumber target"),
                              {"objek": 140, "kpi": 240, "nilai": 80, "target": 70, "arah": 70, "jenis data": 75,
                               "status": 150, "alasan": 260, "sumber target": 330}, 14)
        a.pack(fill="both", expand=True)
        c2 = card(f, "Insight: perubahan dari versi sebelumnya", fill="x", expand=False, pady=0)
        b, self.tv_cmp = tree(c2.body, ("objek", "kpi", "lama", "baru", "jenis", "sebab"), {"objek": 140, "kpi": 240, "sebab": 520}, 5)
        b.pack(fill="both", expand=True)
        self.mon_rows = []

    def _monitor_5g(self):
        from core import monitor as M
        path, towers = self.s.get("ssv5g"), [t.strip() for t in self.m_tower.get().replace(",", " ").split() if t.strip()]
        a, b = self.m_start.get(), self.m_end.get()
        store = self.s["insight_store"]

        def work():
            if not path:
                raise runtime.DataTidakAda("pilih workbook SSV 5G dulu")
            t = M.targets_ssv5g(path)
            raw = M.raw5g(path)
            tws = towers or sorted(raw["WD"]["Tower"].dropna().unique())
            res = [h for tw in tws for h in M.eval_5g(raw, t, tw, a, b)]
            asal = {"target": f"{t[0].sumber} #{t[0].versi}" if t else "-", "jendela": f"{a}..{b}", "tower": ",".join(tws)}
            olds = sorted(Path(store).glob("ssh5g_v*.json"), key=lambda p: int(p.stem.split("_v")[1])) if Path(store).exists() else []
            ins = M.make_insight("ssh5g", res, asal, store)
            cmp = None
            if olds:
                prev = json.loads(olds[-1].read_text(encoding="utf-8"))
                old = M.Insight(prev["nama"], prev["versi"], prev["dibuat"], prev["asal"],
                                [M.Hasil(h["objek"], h["kpi"], h["nilai"], M.Target(**h["target"]), h["status"], h["alasan"])
                                 for h in prev["hasil"]])
                cmp = M.compare(old, ins)
            log.info("SSH 5G %s: %s · insight v%d", ",".join(tws), ins.ringkas(), ins.versi)
            return res, cmp
        def fin(r):
            res, cmp = r
            self.mon_rows = [(h.objek, h.kpi, None if h.nilai is None else round(h.nilai, 4), h.target.nilai, h.target.arah,
                              h.target.grain, h.status, h.alasan, h.target.sumber) for h in res]
            fill(self.tv_mon, self.mon_rows)
            fill(self.tv_cmp, cmp[cmp["jenis"] != "bertahan"].itertuples(index=False) if cmp is not None else [])
        self.job("monitor", work, fin)

    def _kpi_prs(self):
        from core import kpi_prs
        sites = self.m_tower.get().replace(",", " ").split() or [None]
        a, b, arch = self.m_start.get(), self.m_end.get(), self.s["archive_prs"]

        def work():
            out = []
            for site in sites:
                w = kpi_prs.load(arch, site, a, b)
                if w.empty:
                    log.warning("arsip PRS kosong untuk %s %s..%s", site or "semua site", a, b)
                    continue
                d = kpi_prs.summarize(w, "band")
                log.info("KPI PRS %s %s..%s: %d band, %d jam", site, a, b, len(d), int(d["jam"].max()))
                out.append((site, d))
            if not out:
                raise runtime.DataTidakAda("arsip PRS kosong untuk semua site yang diminta")
            return out
        def fin(res):
            rows = [(f"{site} {r['band']}", k, v, "", "", "PRS", "INFO", f"{r['jam']} jam, definisi RNO", "arsip PRS")
                    for site, d in res for _, r in d.iterrows() for k, v in r.items() if k not in ("band", "jam")]
            fill(self.tv_mon, rows)
        self.job("kpi_prs", work, fin)

    def _monitor_hyg(self):
        from core import monitor as M
        p = self.pick("hygiene", types=[("Hygiene Report", "*.xlsx")]) or self.s.get("hygiene")

        def work():
            df = M.hygiene_asm_check(p)
            for r in df.itertuples(index=False):
                log.warning("Hygiene %s: ringkasan %s (%.3f) bertentangan dengan detail %s — target %s",
                            r.tower, r.status_ringkasan, r.nilai_ringkasan, r.status_detail, r.target)
            if df.empty:
                log.info("Hygiene: ringkasan ASM sejalan dengan detail")
            return df
        self.job("hygiene", work, lambda df: fill(self.tv_mon, self.mon_rows + [
            (r.tower, r.kpi, r.nilai_detail, 6, "<", "BH", r.status_detail, f"ringkasan: {r.status_ringkasan}",
             Path(p).name) for r in df.itertuples(index=False)]))

    def _monitor_ta(self):
        import pandas as pd
        from core import monitor as M
        p = self.pick("ta_ssh", types=[("TA", "*.xlsx")]) or self.s.get("ta_ssh")

        def work():
            from python_calamine import CalamineWorkbook
            r = CalamineWorkbook.from_path(p).get_sheet_by_index(0).to_python()
            d = M.ta_check(pd.DataFrame(r[1:], columns=r[0]))
            n = (d["status_monitor"] == M.KURANG).sum()
            if n:
                log.warning("TA: %d sel DATA_TIDAK_LENGKAP (ISD kosong/0) — status 'Overshoot' di berkas tidak dipakai", n)
            return d
        self.job("ta", work, lambda d: fill(self.tv_mon, self.mon_rows + [
            (r["tower id"], f"TA 90% {r['Cell Name']}", r["90% TA MOCN (M)"], r.get("ISD (M)"), "<= ISD", "DAY",
             r["status_monitor"], f"berkas: {r.get('Remark Status', '')}", Path(p).name) for _, r in d.iterrows()]))

    # ── SSH ─────────────────────────────────────────────────────────────
    def _tab_ssh(self, f):
        top = tk.Frame(f, bg=S.BG)
        top.pack(fill="x")
        c = S.Card(top, "Draf 4G KPI dari arsip")
        c.pack(side="left", fill="y")
        g = tk.Frame(c.body, bg=S.PANEL, padx=14, pady=10)
        g.pack(fill="x")
        self.ssh = {k: tk.StringVar(value=v) for k, v in
                    [("site", ""), ("before", ""), ("after", ""), ("tech", "auto"), ("grain", "auto")]}
        for i, (k, t) in enumerate([("site", "Site"), ("before", "Before (awal:akhir)"), ("after", "After (awal:akhir)"),
                                    ("tech", "Tech"), ("grain", "Grain")]):
            ttk.Label(g, text=t, style="PanelSub.TLabel").grid(row=i, column=0, sticky="w", pady=3)
            ttk.Entry(g, textvariable=self.ssh[k], width=30, font=S.F["mono"]).grid(row=i, column=1, padx=8, pady=3, sticky="w")
        btns = tk.Frame(g, bg=S.PANEL)
        btns.grid(row=5, column=1, sticky="w", padx=8, pady=(8, 0))
        ttk.Button(btns, text="Tanggal dari MOCN", command=self._ssh_from_mocn).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Buat draf", style="Primary.TButton", command=self._ssh_draft).pack(side="left")
        w = S.Card(top, "Worklist SSH — MOCN dalam N hari (Tracker) · klik dua kali untuk mengisi")
        w.pack(side="left", fill="both", expand=True, padx=(10, 0))
        wb = tk.Frame(w.body, bg=S.PANEL)
        wb.pack(fill="x", padx=8, pady=(6, 0))
        self.wl_hari = tk.StringVar(value="14")
        self.wl_partner = tk.StringVar(value="ZMG")
        ttk.Label(wb, text="hari", style="PanelSub.TLabel").pack(side="left")
        ttk.Entry(wb, textvariable=self.wl_hari, width=4).pack(side="left", padx=(4, 10))
        ttk.Label(wb, text="partner", style="PanelSub.TLabel").pack(side="left")
        ttk.Entry(wb, textvariable=self.wl_partner, width=8).pack(side="left", padx=(4, 10))
        ttk.Button(wb, text="Muat worklist", command=self._ssh_worklist).pack(side="left")
        aw, self.tv_wl = tree(w.body, ("site", "mocn", "status", "operator", "cluster", "before", "after", "siap"),
                              {"site": 150, "mocn": 125, "status": 65, "operator": 45, "cluster": 200, "before": 95,
                               "after": 95, "siap": 50}, 7)
        aw.pack(fill="both", expand=True)
        self.tv_wl.bind("<Double-1>", self._ssh_pick)
        c2 = card(f, "Tinjauan RNO atas draf terakhir (gerbang G4.5)", fill="x", expand=False, side="bottom", pady=(10, 0))
        g2 = tk.Frame(c2.body, bg=S.PANEL, padx=14, pady=8)
        g2.pack(fill="x")
        self.rev = {k: tk.StringVar(value=v) for k, v in (("peninjau", ""), ("status", "DITERIMA"), ("catatan", ""))}
        ttk.Label(g2, text="Peninjau", style="PanelSub.TLabel").pack(side="left")
        ttk.Entry(g2, textvariable=self.rev["peninjau"], width=18).pack(side="left", padx=(4, 10))
        ttk.Combobox(g2, textvariable=self.rev["status"], values=["DITERIMA", "REVISI"], width=10,
                     state="readonly").pack(side="left", padx=(0, 10))
        ttk.Label(g2, text="Catatan", style="PanelSub.TLabel").pack(side="left")
        ttk.Entry(g2, textvariable=self.rev["catatan"], width=70).pack(side="left", padx=(4, 10))
        ttk.Button(g2, text="Catat tinjauan", command=self._ssh_review).pack(side="left")
        self.draf_card = card(f, "Hasil draf — belum ada", pady=(10, 0))
        self.draf_box = tk.Frame(self.draf_card.body, bg=S.PANEL)
        self.draf_box.pack(fill="both", expand=True)
        self.tv_draf = None
        self.draf_terakhir: Path | None = None

    def _ssh_worklist(self):
        from core.ssh import review as R
        if self.tracker_snap is None:
            log.warning("worklist SSH butuh Master Tracker — muat di tab Tracker atau lewat Data Masuk")
            return
        try:
            hari = int(self.wl_hari.get())
        except ValueError:
            log.warning("hari harus angka")
            return
        snap, partner = self.tracker_snap, self.wl_partner.get().strip() or None

        def work():
            d = R.worklist_mocn(snap, hari, partner=partner)
            if d.empty:
                log.warning("worklist SSH: 0 site %s dengan Actual MOCN dalam %d hari — perlebar 'hari' atau kosongkan "
                            "partner", partner or "", hari)
            else:
                log.info("worklist SSH: %d site MOCN dalam %d hari (%d siap, %d menunggu H+1 lewat)", len(d), hari,
                         int((d["siap"] == "siap").sum()), int((d["siap"] == "tunggu").sum()))
            return d
        self.job("worklist", work, lambda d: fill(self.tv_wl, d.itertuples(index=False, name=None)))

    def _ssh_pick(self, _e=None):
        sel = self.tv_wl.selection()
        if not sel:
            return
        site, _m, _s, _o, _c, b, a, _r = self.tv_wl.item(sel[0], "values")
        self.ssh["site"].set(site)
        self.ssh["before"].set(b)
        self.ssh["after"].set(a)
        log.info("worklist → %s · Before %s · After %s", site, b, a)

    def _ssh_show(self, cols, rows, path):
        for w in self.draf_box.winfo_children():
            w.destroy()
        widths = {c: (300 if c == "KPI" else 420 if c == "Catatan" else 70 if c in ("Level",) else 170 if c == "Vonis"
                      else 110 if c.startswith("Vonis ")
                      else 90 if c == "Ambang" else 80)
                  for c in cols}
        a, self.tv_draf = tree(self.draf_box, tuple(cols), widths, 10)
        a.pack(fill="both", expand=True)
        self.tv_draf.tag_configure("bad", foreground="#B42318")
        self.tv_draf.tag_configure("ok", foreground="#067647")
        self.tv_draf.tag_configure("na", foreground="#8E99A8")
        self.tv_draf.tag_configure("cat", background="#EEF1F5", font=S.F["h2"])
        for r in rows:
            v = r[-2]
            tag = ("bad" if v == "NOT PASS" else "ok" if v == "PASS" else "na" if v == "BELUM DIPETAKAN" else
                   "cat" if v == "KATEGORI" else "na" if str(v).startswith("N/A") else "")
            r = r[:-2] + ("", r[-1]) if v == "KATEGORI" else r
            self.tv_draf.insert("", "end", values=r, tags=(tag,))
        n = {k: sum(1 for r in rows if r[-2] == k) for k in ("PASS", "NOT PASS", "BELUM DIPETAKAN")}  # vonis per KPI
        self.draf_card.title.configure(text=f"Hasil draf — {path.name} · PASS {n['PASS']} · NOT PASS {n['NOT PASS']} · "
                                            f"belum dipetakan {n['BELUM DIPETAKAN']}")

    def _ssh_review(self):
        """Tinjauan RNO diikat ke draf TERAKHIR yang dibuat di sesi ini (nama + sha256).
        Disimpan di state/review; gerbang G4.5 juga membaca tests/review (lama)."""
        from core.ssh import review as R
        v = {k: x.get().strip() for k, x in self.rev.items()}
        rec = {"site": self.ssh["site"].get().strip(), "peninjau": v["peninjau"], "status": v["status"],
               "catatan": v["catatan"], "periode": f"Before {self.ssh['before'].get()} · After {self.ssh['after'].get()}"}
        if self.draf_terakhir is None:
            log.warning("belum ada draf di sesi ini — tinjauan dicatat tanpa ikatan berkas")
        try:
            p = R.simpan_tinjauan(STATE / "review", rec, self.draf_terakhir)
        except runtime.KontrakRusak as e:
            log.warning("%s", e)
            return
        (log.info if v["status"] == "DITERIMA" else log.warning)("tinjauan RNO %s: %s oleh %s → %s", rec["site"],
                                                                v["status"], v["peninjau"], p.name)

    def _ssh_from_mocn(self):
        """Before = hari sebelum MOCN, After = hari sesudah MOCN (MocnEvent dari Tracker)."""
        from core import siteref_model as SM
        site = self.ssh["site"].get().strip()
        if self.tracker_snap is None or not site:
            log.warning("isi Site dan muat Master Tracker dulu")
            return
        ev = SM.mocn_events(self.tracker_snap, [site])
        if not ev:
            log.warning("%s: tidak ada Actual MOCN Date di Tracker", site)
            return
        d = ev[0].waktu.normalize()
        b, a = (d - timedelta(days=1)).strftime("%Y-%m-%d"), (d + timedelta(days=1)).strftime("%Y-%m-%d")
        self.ssh["before"].set(f"{b}:{b}")
        self.ssh["after"].set(f"{a}:{a}")
        log.info("%s: MOCN %s (%s) → Before %s, After %s", site, ev[0].waktu, ev[0].status, b, a)

    def _ssh_auto(self, v, s):
        """tech/grain 'auto' diisi dari isi arsip dan Tracker; site pasangan (Pair Site ID di Tracker)
        ikut dihitung karena SSV mengatribusikan cell pasangan ke Final TowerID site KEEP."""
        arch = Path(s["archive"])
        site = v["site"]
        snap = self.tracker_snap
        if v["tech"].lower() in ("", "auto"):
            op = None
            if snap is not None and site in set(snap["Site ID Final"]):
                op = str(snap.set_index("Site ID Final").at[site, "Operator"])
            v["tech"] = "4G_SF" if op == "SF" else "4G_XL"
            log.info("tech otomatis: %s (operator Tracker: %s)", v["tech"], op or "tidak diketahui")
        if v["grain"].lower() in ("", "auto"):          # F7-11: store bersama dulu, arsip lama cadangan
            from core.ssh import draft as _D
            v["grain"], ada, asal = _D.pilih_grain(arch, s.get("kpi_archive"), v["tech"])
            log.info("grain otomatis: %s (tersedia %s, %s: %s)", v["grain"], v["tech"], asal, ada or "-")
        if snap is not None and site in set(snap["Site ID Final"]):
            t = snap.set_index("Site ID Final")
            pair = str(t.at[site, "Pair Site ID"]).strip()
            old2fin = dict(zip(snap["Site ID Old"].astype(str), snap["Site ID Final"]))
            pf = old2fin.get(pair, pair if pair in t.index else None)
            if pf and pf != site:
                v["site_query"] = f"{site}|{pf}"
                log.info("site pasangan ikut dihitung: %s (Pair Type %s) — seperti Final TowerID di SSV",
                         pf, t.at[site, "Pair Type"])
        v.setdefault("site_query", site)
        return v

    def _ssh_draft(self):
        from core.ssh import draft, review as R
        v = {k: x.get().strip() for k, x in self.ssh.items()}
        s = dict(self.s)
        if not v["site"]:
            log.warning("isi Site (atau klik dua kali satu baris worklist)")
            return
        try:
            bef, aft = R.periksa_jendela(v["before"], v["after"])
        except runtime.KontrakRusak as e:
            log.warning("%s", e)
            return
        cells = self.sr_cells
        def work():
            nonlocal v, cells
            cells = self._peta_store(s, cells)           # F7-14: store bersama tanpa siteref F3 → siteref ingest
            v = self._ssh_auto(v, s)           # baca Tracker/arsip: di thread pekerja, bukan di thread UI
            here = Path(draft.__file__).parent
            mp = here / ("kpi_mapping_4g_sf.csv" if v["tech"].upper() == "4G_SF" else "kpi_mapping_4g.csv")
            log.info("pemetaan KPI: %s", mp.name)
            baris, sectors, belum = draft.build(Path(s["archive"]), here / "profil_ssh_4g_EXP.csv",
                                                mp, bef, aft, v["site_query"] or None, v["tech"], v["grain"],
                                                archive_prs=Path(s["archive_prs"]), kpi_root=s.get("kpi_archive"),
                                                peta=cells, log=log.info)   # F6 A2: store bersama, cadangan arsip lama
            nbh = sum(1 for x in baris if "butuh tarikan BH" in str(x.get("catatan", "")))
            if nbh:
                log.warning("%d KPI bersumber BH menunggu tarikan BH PMOWS (template RAN_4G_Connected_User)", nbh)
            if not sectors:
                raise runtime.DataTidakAda(
                    f"arsip {v['tech']} grain {v['grain']} tidak punya baris untuk {v['site_query']} pada "
                    f"{bef[0]}..{aft[1]} — cek: tarikan untuk tanggal itu sudah masuk, tech/grain benar, "
                    "dan site_id terisi saat ingest (siteref)")
            out = R.path_draf(Path(s["harian_out"]), v["site"])
            out.parent.mkdir(parents=True, exist_ok=True)
            path, counts = draft.write(baris, sectors, belum, out, {"site": v["site"], "before": bef, "after": aft})
            log.info("draf SSH → %s · sektor %s · %s", path, sectors, counts)
            cols, rows = R.tabel_draf(baris, sectors)
            return cols, rows, Path(path)

        def fin(r):
            cols, rows, path = r
            self.draf_terakhir = path
            self._ssh_show(cols, rows, path)
        self.job("ssh", work, fin)

    # ── Request (F5) ────────────────────────────────────────────────────
    def _tab_request(self, f):
        """Request RNO dari arsip lokal: site/cluster + KPI + tanggal + grain + level → satu Excel. Kalender cakupan."""
        from core import request as RQ
        top = tk.Frame(f, bg=S.BG)
        top.pack(fill="x")
        c1 = card(top, "Site / cluster (tempel bebas; H_… diurai lewat siteref)", side="left", fill="both", expand=False)
        self.rq_sites = tk.Text(c1.body, width=34, height=11, font=S.F["mono"], bd=0, highlightthickness=1,
                                highlightbackground=S.LINE)
        self.rq_sites.pack(fill="both", expand=True, padx=8, pady=8)
        c2 = card(top, "KPI", side="left", fill="both", expand=False, padx=(10, 0))
        self.rq_preset = tk.StringVar(value="Workable")
        pr = tk.Frame(c2.body, bg=S.PANEL)
        pr.pack(fill="x", padx=8, pady=(8, 4))
        ttk.Label(pr, text="Preset", style="PanelSub.TLabel").pack(side="left")
        ttk.Combobox(pr, textvariable=self.rq_preset, values=list(RQ.PRESET) + ["kustom"], width=14,
                     state="readonly").pack(side="left", padx=6)
        self.rq_kpi = tk.Listbox(c2.body, selectmode="extended", height=10, width=34, exportselection=False,
                                 font=S.F["small"], bd=0, highlightthickness=1, highlightbackground=S.LINE)
        self.rq_kpi.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self._rq_map = RQ.kpi_map()
        for k, r in self._rq_map.items():
            self.rq_kpi.insert("end", f"{k}  [{r['status']}]")
        self.rq_preset.trace_add("write", lambda *a: self._rq_pilih_preset())
        c3 = card(top, "Rentang · grain · level", side="left", fill="both", expand=True, padx=(10, 0))
        g = tk.Frame(c3.body, bg=S.PANEL, padx=10, pady=8)
        g.pack(fill="both", expand=True)
        kemarin = datetime.now().date() - timedelta(days=1)
        self.rq = {k: tk.StringVar(value=v) for k, v in (
            ("dari", f"{kemarin - timedelta(days=6):%Y-%m-%d}"), ("sampai", f"{kemarin:%Y-%m-%d}"), ("grain", "1d"),
            ("level", "site"), ("km", "0"), ("peminta", ""), ("catatan", ""))}
        for i, (k, t) in enumerate((("dari", "Dari"), ("sampai", "Sampai"), ("km", "Neighbor (km, 0 = tidak)"),
                                    ("peminta", "Peminta (RNO)"), ("catatan", "Catatan"))):
            ttk.Label(g, text=t, style="PanelSub.TLabel").grid(row=i, column=0, sticky="w", pady=2)
            ttk.Entry(g, textvariable=self.rq[k], width=24 if k != "catatan" else 40,
                      font=S.F["mono"]).grid(row=i, column=1, columnspan=3, sticky="w", padx=6, pady=2)
        ttk.Label(g, text="Grain", style="PanelSub.TLabel").grid(row=5, column=0, sticky="w", pady=2)
        for j, (v, t) in enumerate((("1d", "Daily"), ("1h", "Hourly"))):
            ttk.Radiobutton(g, text=t, value=v, variable=self.rq["grain"]).grid(row=5, column=1 + j, sticky="w", padx=6)
        ttk.Label(g, text="Level", style="PanelSub.TLabel").grid(row=6, column=0, sticky="w", pady=2)
        for j, v in enumerate(RQ.LEVEL):
            ttk.Radiobutton(g, text=v, value=v, variable=self.rq["level"]).grid(row=6, column=1 + j, sticky="w", padx=6)
        b = tk.Frame(g, bg=S.PANEL)
        b.grid(row=7, column=0, columnspan=4, sticky="w", pady=(8, 0))
        ttk.Button(b, text="Buat Excel", style="Primary.TButton", command=self._rq_run).pack(side="left")
        ttk.Button(b, text="Buka Excel", command=lambda: self._rq_last and self._open_path(self._rq_last)).pack(side="left", padx=6)
        ttk.Button(b, text="Buka folder", command=lambda: self._open_path(Path(self.s["harian_out"]) / "request")).pack(side="left")
        self.rq_info = tk.Label(g, text="", bg=S.PANEL, fg=S.SUB, font=S.F["small"], justify="left", anchor="w")
        self.rq_info.grid(row=8, column=0, columnspan=4, sticky="w", pady=(6, 0))
        self._rq_last = None
        bot = tk.Frame(f, bg=S.BG)
        bot.pack(fill="both", expand=True, pady=(10, 0))
        ck = card(bot, "Kalender cakupan arsip — ✔ PASS · ◐ partial · BH busy hour · — kosong", side="left", fill="both",
                  expand=True)
        kb = tk.Frame(ck.body, bg=S.PANEL)
        kb.pack(fill="x", padx=8, pady=(6, 0))
        ttk.Button(kb, text="Muat kalender", command=self._kal_refresh).pack(side="left")
        self.kal_box = tk.Frame(ck.body, bg=S.PANEL)
        self.kal_box.pack(fill="both", expand=True, padx=8, pady=6)
        self.tv_kal = None
        self.kal_tarik = tk.Text(ck.body, height=5, font=S.F["small"], bd=0, wrap="word", highlightthickness=1,
                                 highlightbackground=S.LINE)
        self.kal_tarik.pack(fill="x", padx=8, pady=(0, 8))
        cr = card(bot, "Riwayat request — pilih lalu Ulangi", side="left", fill="both", expand=True, padx=(10, 0))
        rb = tk.Frame(cr.body, bg=S.PANEL)
        rb.pack(fill="x", padx=8, pady=(6, 0))
        ttk.Button(rb, text="Muat riwayat", command=self._rq_hist).pack(side="left")
        ttk.Button(rb, text="Ulangi terpilih", command=self._rq_ulang).pack(side="left", padx=6)
        a, self.tv_rq = tree(cr.body, ("waktu", "peminta", "site", "kpi", "rentang", "grain", "level", "baris", "berkas"),
                             {"waktu": 130, "peminta": 90, "site": 60, "kpi": 60, "rentang": 160, "grain": 45, "level": 50,
                              "baris": 55, "berkas": 260}, 8)
        a.pack(fill="both", expand=True, padx=8, pady=6)
        self._rq_hist_rows: list = []
        self._rq_pilih_preset()

    def _rq_pilih_preset(self):
        from core import request as RQ
        p = self.rq_preset.get()
        if p not in RQ.PRESET:
            return
        self.rq_kpi.selection_clear(0, "end")
        for i, k in enumerate(self._rq_map):
            if k in RQ.PRESET[p]:
                self.rq_kpi.selection_set(i)

    def _rq_req(self):
        from core import request as RQ
        v = {k: x.get().strip() for k, x in self.rq.items()}
        kpi = [list(self._rq_map)[i] for i in self.rq_kpi.curselection()]
        for k in ("dari", "sampai"):
            datetime.strptime(v[k], "%Y-%m-%d")
        if not kpi:
            raise ValueError("pilih minimal satu KPI")
        return RQ.Permintaan(sites=self.rq_sites.get("1.0", "end").split(), kpi=kpi, dari=v["dari"], sampai=v["sampai"],
                             grain=v["grain"], level=v["level"], neighbor_km=float(v["km"] or 0), peminta=v["peminta"],
                             catatan=v["catatan"], tdd=float(str(self.s.get("tdd_faktor", "0.66")).replace(",", ".")))

    def _rq_run(self, req=None):
        try:
            req = req or self._rq_req()
        except ValueError as e:
            log.warning("Request: %s (tanggal YYYY-MM-DD, neighbor angka km)", e)
            return
        s, cells = dict(self.s), self.sr_cells

        def work():
            from core import request as RQ
            sites, cat = RQ.urai_site(req.sites, cells)
            if req.neighbor_km > 0:
                tambah, c2 = RQ.neighbor(sites, RQ.koordinat(s.get("koordinat_site"), STATE), req.neighbor_km)
                sites, cat = sites + tambah, cat + c2
            for c in cat:
                log.info("Request: %s", c)
            if not sites:
                raise runtime.DataTidakAda("daftar site kosong — tempel Tower ID atau nama cluster H_…")
            req.sites = sites
            if cells is None:
                log.warning("Request: siteref belum dimuat — cell → site memakai tag #TOWER# di nama NE (cluster kosong)")
            h = RQ.hitung(req, s["kpi_archive"], cells, s["archive"], log.info)
            nama = re.sub(r"\W+", "_", req.peminta or "rno").strip("_")
            out = RQ.tulis(h, Path(s["harian_out"]) / "request" / f"Request_{nama}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
            RQ.catat_riwayat(STATE, req, out, len(h["data"]))
            log.info("Request → %s · %d baris · %d site · %s s/d %s %s level %s", out.name, len(h["data"]), len(sites),
                     req.dari, req.sampai, req.grain, req.level)
            for b, k in h["cakupan"].itertuples(index=False):
                log.warning("Request cakupan · %s: %s", b, k)
            return out, h
        self.job("request", work, self._rq_done)

    def _rq_done(self, res):
        out, h = res
        self._rq_last = out
        n_kpi = int((h["sumber"]["Sumber"] == "PRS").sum()) if len(h["sumber"]) else 0
        self.rq_info.configure(text=f"{out.name} · {len(h['data'])} baris · {n_kpi}/{len(h['sumber'])} KPI dari PRS · "
                                    f"{len(h['cakupan'])} catatan cakupan (lihat sheet Cakupan / log)")
        self._rq_hist()

    def _rq_hist(self):
        from core import request as RQ
        self._rq_hist_rows = list(reversed(RQ.riwayat(STATE)))[:200]
        fill(self.tv_rq, [(r.get("waktu", ""), r.get("peminta", ""), len(r.get("sites", [])), len(r.get("kpi", [])),
                           f"{r.get('dari')} s/d {r.get('sampai')}", r.get("grain", ""), r.get("level", ""),
                           r.get("baris", ""), Path(r.get("berkas", "")).name) for r in self._rq_hist_rows])

    def _rq_ulang(self):
        from core import request as RQ
        sel = self.tv_rq.selection()
        if not sel:
            log.warning("pilih satu baris riwayat dulu")
            return
        r = self._rq_hist_rows[self.tv_rq.index(sel[0])]
        req = RQ.dari_riwayat(r)
        self.rq_sites.delete("1.0", "end")
        self.rq_sites.insert("1.0", "\n".join(req.sites))
        for k in ("dari", "sampai", "grain", "level", "peminta", "catatan"):
            self.rq[k].set(getattr(req, k))
        self.rq["km"].set("0")                            # site neighbor sudah termasuk di daftar riwayat
        self.rq_preset.set("kustom")
        self.rq_kpi.selection_clear(0, "end")
        for i, k in enumerate(self._rq_map):
            if k in req.kpi:
                self.rq_kpi.selection_set(i)
        log.info("riwayat %s (%s) dimuat ke form — Buat Excel untuk mengulang", r.get("waktu"), r.get("peminta") or "-")

    def _kal_refresh(self):
        s = dict(self.s)
        try:
            sampai = datetime.strptime(self.rq["sampai"].get().strip(), "%Y-%m-%d").date()
        except ValueError:
            sampai = datetime.now().date() - timedelta(days=1)
        dari = sampai - timedelta(days=34)

        def work():
            from core import arsip_kpi as A
            return A.cakupan(s["kpi_archive"], dari, sampai, s["archive"], int(s["hourly_penuh"]))

        def fin(res):
            kunci, kal, tarik = res
            for w in self.kal_box.winfo_children():
                w.destroy()
            if not kunci:
                tk.Label(self.kal_box, text="arsip KPI masih kosong — Proses inbox (tab Data)", bg=S.PANEL,
                         fg=S.SUB).pack(anchor="w")
            else:
                cols = ("tanggal",) + tuple(kunci)
                a, self.tv_kal = tree(self.kal_box, cols, {c: (90 if c == "tanggal" else 170) for c in cols}, 12)
                a.pack(fill="both", expand=True)
                ikon = {"PASS": "✔", "partial": "◐", "BH": "BH", "kosong": "—"}
                rows = []
                for i in range((sampai - dari).days + 1):
                    d = sampai - timedelta(days=i)
                    rows.append((f"{d}",) + tuple(
                        (lambda st_t: f"{ikon[st_t[0]]} {st_t[1]}" if st_t[0] != "kosong" else "—")(
                            kal.get(d, {}).get(k, ("kosong", ""))) for k in kunci))
                fill(self.tv_kal, rows)
            self.kal_tarik.delete("1.0", "end")
            self.kal_tarik.insert("1.0", ("TARIK ULANG\n" + "\n".join(tarik)) if tarik else
                                  "tarik ulang: tidak ada (dalam retensi server)")
        self.job("kalender", work, fin)

    # ── Pengaturan ──────────────────────────────────────────────────────
    def _tab_settings(self, f):
        c = card(f, "Lokasi data")
        g = tk.Frame(c.body, bg=S.PANEL, padx=14, pady=10)
        g.pack(fill="both", expand=True)
        self.set_vars = {}
        for i, k in enumerate(DEFAULTS):
            ttk.Label(g, text=k, style="PanelSub.TLabel").grid(row=i, column=0, sticky="w", pady=1)
            v = tk.StringVar(value=self.s.get(k, ""))
            self.set_vars[k] = v
            ttk.Entry(g, textvariable=v, width=110, font=S.F["mono"]).grid(row=i, column=1, padx=8, pady=1, sticky="w")
        row = tk.Frame(f, bg=S.BG)
        row.pack(fill="x")
        ttk.Button(row, text="Simpan", style="Primary.TButton", command=self._settings_save).pack(side="left")
        ttk.Button(row, text="Jalankan gerbang F0–F5", command=self._gates).pack(side="left", padx=6)

    def _settings_save(self):
        lama = self.s.get("kpi_archive")
        self.s.update({k: v.get() for k, v in self.set_vars.items()})
        baru = self.s.get("kpi_archive")
        if lama and baru != lama and Path(lama).exists() and any(Path(lama).glob("source=*")):
            log.warning("lokasi arsip KPI diganti %s → %s: isi arsip lama TIDAK dipindah otomatis — salin seluruh folder "
                        "(source=…, _batch.csv) ke lokasi baru bila ingin meneruskan histori", lama, baru)
        save_settings(self.s)
        if hasattr(self, "inbox_lbl"):
            self._inbox_label()
        self._refresh_versions()
        log.info("pengaturan disimpan → %s", SETTINGS)

    def _gates(self):
        def work():
            for t in ("tests/run_gates.py", "tests/run_gates_f1.py", "tests/run_gates_f2.py", "tests/run_gates_f3.py",
                      "tests/run_gates_f4.py", "tests/run_gates_f5.py"):
                if (ROOT / t).exists():
                    r = subprocess.run([sys.executable, "-W", "ignore", t], cwd=ROOT, capture_output=True, text=True)
                    for line in r.stdout.splitlines():
                        if line[:2] == "G" or line.startswith(("P1", "P2", "P3")):
                            (log.warning if "FAIL" in line else log.info)(line[:200])
        self.job("gerbang", work)


def main():
    STATE.mkdir(parents=True, exist_ok=True)
    Workbench().mainloop()


if __name__ == "__main__":
    main()
