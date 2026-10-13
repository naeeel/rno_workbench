#!/usr/bin/env python3
"""
prs_xml_gui.py - GUI "Template PRS (XML)" untuk request KPI ad-hoc dari RNO.

Alur: pilih KPI (atau preset, mis. Payload)  +  tempel daftar site
      -> app mencari cell tiap site di whole-network export 69/197
      -> keluar SATU XML per server berisi sheet 4G dan/atau 5G, siap impor ke PRS.

Bisa berdiri sendiri (python prs_xml_gui.py) atau ditanam sebagai tab di
site_template_gui.py:
    from prs_xml_gui import PrsXmlFrame
    PrsXmlFrame(notebook).pack(...)   # atau notebook.add(PrsXmlFrame(notebook), text="XML PRS")
"""
from __future__ import annotations

import json
import logging
import queue
import threading
import tkinter as tk
from datetime import datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from core.prs import xml_builder as B

HERE = Path(__file__).resolve().parent
SETTINGS = HERE / "prs_xml_gui_settings.json"
PRESETS = HERE.parent / "data" / "kpi_presets.json"
FONT = ("Consolas", 9)


class _QueueHandler(logging.Handler):
    def __init__(self, q):
        super().__init__()
        self.q = q

    def emit(self, record):
        self.q.put(record)


class PrsXmlFrame(ttk.Frame):
    def __init__(self, master):
        super().__init__(master, padding=4)
        self.exports: dict[str, B.Export] = {}          # path -> Export (cache)
        self.libs: list[list] = []                      # [path, ip_scope]
        self.union_lib = B.Library()
        self.rinjani = None                             # B.Rinjani (cache)
        self.selected: dict[str, list] = {"4G": [], "5G": []}
        self.busy = False
        self.logq = queue.Queue()
        self.uiq = queue.Queue()          # thread pekerja -> thread UI (Tk tidak thread-safe)
        h = _QueueHandler(self.logq)
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S"))
        B.log.addHandler(h)
        B.log.setLevel(logging.INFO)
        self._build()
        self._load_settings()
        self.after(100, self._drain_log)

    # ------------------------------------------------------------------ UI
    def _build(self):
        pw = ttk.PanedWindow(self, orient="vertical")
        pw.pack(fill="both", expand=True)
        top = ttk.Frame(pw)
        pw.add(top, weight=3)
        logf = ttk.LabelFrame(pw, text="Log")
        pw.add(logf, weight=1)

        top.columnconfigure(0, weight=3)
        top.columnconfigure(1, weight=2)
        top.columnconfigure(2, weight=4)
        top.rowconfigure(0, weight=1)

        # --- kolom 1: sumber -------------------------------------------------
        src = ttk.Frame(top)
        src.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        src.rowconfigure(1, weight=1)
        src.rowconfigure(4, weight=1)
        src.columnconfigure(0, weight=1)
        ttk.Label(src, text="Whole-network export (LTE/NR Cell, per IP)").grid(row=0, column=0, sticky="w")
        self.tv_exp = ttk.Treeview(src, columns=("ip", "tech", "baris", "status"), height=5)
        for c, w in (("#0", 230), ("ip", 40), ("tech", 40), ("baris", 70), ("status", 90)):
            self.tv_exp.column(c, width=w, stretch=c == "#0")
        for c, t in (("#0", "Berkas"), ("ip", "IP"), ("tech", "Tech"), ("baris", "Baris"), ("status", "Status")):
            self.tv_exp.heading(c, text=t)
        self.tv_exp.grid(row=1, column=0, sticky="nsew")
        b = ttk.Frame(src)
        b.grid(row=2, column=0, sticky="w", pady=2)
        ttk.Button(b, text="Tambah…", command=self._add_exports).pack(side="left")
        ttk.Button(b, text="Hapus", command=self._del_exports).pack(side="left", padx=2)
        ttk.Button(b, text="Muat ulang", command=self._reload_exports).pack(side="left")

        ttk.Label(src, text="Pustaka KPI (template XML) — IP kosong = semua server").grid(row=3, column=0, sticky="w", pady=(6, 0))
        self.tv_lib = ttk.Treeview(src, columns=("ip",), height=4)
        self.tv_lib.column("#0", width=300, stretch=True)
        self.tv_lib.column("ip", width=60, stretch=False)
        self.tv_lib.heading("#0", text="Berkas (urutan = prioritas)")
        self.tv_lib.heading("ip", text="IP")
        self.tv_lib.grid(row=4, column=0, sticky="nsew")
        b = ttk.Frame(src)
        b.grid(row=5, column=0, sticky="w", pady=2)
        ttk.Button(b, text="Tambah…", command=self._add_libs).pack(side="left")
        ttk.Button(b, text="Hapus", command=self._del_lib).pack(side="left", padx=2)
        ttk.Button(b, text="▲", width=3, command=lambda: self._move_lib(-1)).pack(side="left")
        ttk.Button(b, text="▼", width=3, command=lambda: self._move_lib(1)).pack(side="left")
        ttk.Label(b, text=" IP:").pack(side="left")
        self.lib_ip = ttk.Entry(b, width=5)
        self.lib_ip.pack(side="left")
        ttk.Button(b, text="Set", command=self._set_lib_ip).pack(side="left", padx=2)

        c = ttk.Frame(src)
        c.grid(row=6, column=0, sticky="ew", pady=(4, 0))
        c.columnconfigure(1, weight=1)
        ttk.Label(c, text="Katalog (opsional)").grid(row=0, column=0, sticky="w")
        self.catalog = tk.StringVar()
        ttk.Entry(c, textvariable=self.catalog).grid(row=0, column=1, sticky="ew", padx=2)
        ttk.Button(c, text="…", width=3, command=lambda: self._pick(self.catalog, [("CSV", "*.csv")])).grid(row=0, column=2)
        ttk.Label(c, text="Rinjani (cluster)").grid(row=1, column=0, sticky="w", pady=(2, 0))
        self.rinjani_path = tk.StringVar()
        ttk.Entry(c, textvariable=self.rinjani_path).grid(row=1, column=1, sticky="ew", padx=2, pady=(2, 0))
        ttk.Button(c, text="…", width=3, command=self._pick_rinjani).grid(row=1, column=2, pady=(2, 0))
        self.cluster_col = tk.StringVar(value="HTI Cluster Name")
        cb2 = ttk.Combobox(c, textvariable=self.cluster_col, values=["HTI Cluster Name", "Cluster Name"],
                           width=16, state="readonly")
        cb2.grid(row=2, column=1, sticky="w", padx=2)
        cb2.bind("<<ComboboxSelected>>", lambda e: self._load_rinjani())
        self.lbl_rj = ttk.Label(c, text="-")
        self.lbl_rj.grid(row=2, column=1, sticky="e")

        # --- kolom 2: site ---------------------------------------------------
        st = ttk.Frame(top)
        st.grid(row=0, column=1, sticky="nsew", padx=4)
        st.rowconfigure(1, weight=1)
        st.columnconfigure(0, weight=1)
        hdr = ttk.Frame(st)
        hdr.grid(row=0, column=0, sticky="ew")
        ttk.Label(hdr, text="Site ID / ID lama SF / nama cluster").pack(side="left")
        self.lbl_nsite = ttk.Label(hdr, text="0")
        self.lbl_nsite.pack(side="right")
        self.txt_sites = tk.Text(st, width=22, font=FONT, undo=True)
        self.txt_sites.grid(row=1, column=0, sticky="nsew")
        self.txt_sites.bind("<<Modified>>", self._count_sites)
        b = ttk.Frame(st)
        b.grid(row=2, column=0, sticky="w", pady=2)
        ttk.Button(b, text="Impor TXT/CSV/XLSX…", command=self._import_sites).pack(side="left")
        ttk.Button(b, text="Bersihkan", command=lambda: self.txt_sites.delete("1.0", "end")).pack(side="left", padx=2)

        # --- kolom 3: KPI ----------------------------------------------------
        kp = ttk.Frame(top)
        kp.grid(row=0, column=2, sticky="nsew", padx=(4, 0))
        kp.columnconfigure(0, weight=1)
        kp.columnconfigure(2, weight=1)
        kp.rowconfigure(2, weight=1)
        f = ttk.Frame(kp)
        f.grid(row=0, column=0, columnspan=3, sticky="ew")
        ttk.Label(f, text="Tech").pack(side="left")
        self.tech = tk.StringVar(value="4G")
        cb = ttk.Combobox(f, textvariable=self.tech, values=["4G", "5G"], width=4, state="readonly")
        cb.pack(side="left", padx=2)
        cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_kpi())
        ttk.Label(f, text="Cari").pack(side="left", padx=(6, 0))
        self.search = tk.StringVar()
        self.search.trace_add("write", lambda *a: self._refresh_kpi())
        ttk.Entry(f, textvariable=self.search, width=18).pack(side="left", padx=2)
        ttk.Label(f, text="Preset").pack(side="left", padx=(6, 0))
        self.preset = tk.StringVar()
        self.cb_preset = ttk.Combobox(f, textvariable=self.preset, width=16, state="readonly")
        self.cb_preset.pack(side="left", padx=2)
        ttk.Button(f, text="Pakai", command=self._apply_preset).pack(side="left")
        ttk.Button(f, text="Simpan…", command=self._save_preset).pack(side="left", padx=2)

        ttk.Label(kp, text="Tersedia (pustaka)").grid(row=1, column=0, sticky="w")
        ttk.Label(kp, text="Dipilih (semua tech)").grid(row=1, column=2, sticky="w")
        self.lb_avail = tk.Listbox(kp, selectmode="extended", font=FONT, exportselection=False)
        self.lb_avail.grid(row=2, column=0, sticky="nsew")
        self.lb_avail.bind("<Double-1>", lambda e: self._add_kpi())
        mid = ttk.Frame(kp)
        mid.grid(row=2, column=1, padx=2)
        ttk.Button(mid, text="→", width=3, command=self._add_kpi).pack(pady=2)
        ttk.Button(mid, text="←", width=3, command=self._del_kpi).pack(pady=2)
        ttk.Button(mid, text="✕", width=3, command=self._clear_kpi).pack(pady=2)
        self.lb_sel = tk.Listbox(kp, selectmode="extended", font=FONT, exportselection=False)
        self.lb_sel.grid(row=2, column=2, sticky="nsew")
        self.lb_sel.bind("<Double-1>", lambda e: self._del_kpi())

        # --- opsi + tombol ---------------------------------------------------
        op = ttk.LabelFrame(top, text="Opsi")
        op.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(4, 0))
        now = datetime.now().replace(minute=0, second=0, microsecond=0)
        self.v = {
            "begin": tk.StringVar(value=(now - timedelta(days=7)).strftime("%Y-%m-%d 00:00")),
            "end": tk.StringVar(value=(now - timedelta(days=1)).strftime("%Y-%m-%d 23:59")),
            "label": tk.StringVar(value="REQ"),
            "mode": tk.StringVar(value="cell"),
            "dual": tk.StringVar(value="active"),
            "siblings": tk.BooleanVar(value=True),
            "drop_inactive": tk.BooleanVar(value=False),
            "bands": tk.StringVar(value=""),
            "out": tk.StringVar(value=str(HERE / "output_xml")),
            "groups": tk.StringVar(value="Taishan01 Taishan02"),
            "grain": tk.StringVar(value="hour"),
            "yesterday": tk.BooleanVar(value=False),
            "ip": tk.StringVar(value=""),
        }
        r = 0
        for lbl, key, w in (("Mulai", "begin", 16), ("Selesai", "end", 16), ("Label", "label", 14),
                            ("Band (spasi, kosong=semua)", "bands", 10)):
            ttk.Label(op, text=lbl).grid(row=r, column=len(op.grid_slaves(row=r)), sticky="w", padx=(4, 0))
            ttk.Entry(op, textvariable=self.v[key], width=w).grid(row=r, column=len(op.grid_slaves(row=r)), padx=2)
        ttk.Label(op, text="Objek").grid(row=r, column=len(op.grid_slaves(row=r)), padx=(6, 0))
        ttk.Combobox(op, textvariable=self.v["mode"], values=["cell", "ne", "view"], width=5, state="readonly").grid(
            row=r, column=len(op.grid_slaves(row=r)))
        ttk.Label(op, text="Site di 2 server").grid(row=r, column=len(op.grid_slaves(row=r)), padx=(6, 0))
        ttk.Combobox(op, textvariable=self.v["dual"], values=["active", "both", "first"], width=7,
                     state="readonly").grid(row=r, column=len(op.grid_slaves(row=r)))
        r = 2
        ttk.Label(op, text="Grup view (mode view)").grid(row=r, column=0, columnspan=2, sticky="w", padx=4)
        ttk.Entry(op, textvariable=self.v["groups"], width=26).grid(row=r, column=2, columnspan=2, sticky="w")
        ttk.Label(op, text="Grain").grid(row=r, column=4, sticky="e")
        ttk.Combobox(op, textvariable=self.v["grain"], values=["hour", "day"], width=5,
                     state="readonly").grid(row=r, column=5, sticky="w", padx=2)
        ttk.Checkbutton(op, text="Tanggal relatif: kemarin", variable=self.v["yesterday"]).grid(
            row=r, column=6, columnspan=2, sticky="w")
        ttk.Label(op, text="Pustaka IP").grid(row=r, column=8, sticky="e")
        ttk.Entry(op, textvariable=self.v["ip"], width=5).grid(row=r, column=9, sticky="w")
        r = 1
        ttk.Checkbutton(op, text="Sertakan _Num/_Den", variable=self.v["siblings"]).grid(row=r, column=0, columnspan=2, sticky="w", padx=4)
        ttk.Checkbutton(op, text="Buang cell nonaktif", variable=self.v["drop_inactive"]).grid(row=r, column=2, columnspan=2, sticky="w")
        ttk.Label(op, text="Folder output").grid(row=r, column=4, sticky="e")
        ttk.Entry(op, textvariable=self.v["out"], width=40).grid(row=r, column=5, columnspan=4, sticky="ew", padx=2)
        ttk.Button(op, text="…", width=3, command=self._pick_out).grid(row=r, column=9)
        self.btn = ttk.Button(op, text="Buat XML", command=self._generate)
        self.btn.grid(row=0, column=20, rowspan=3, sticky="ns", padx=6, pady=2)
        self.pb = ttk.Progressbar(op, mode="indeterminate", length=80)
        self.pb.grid(row=0, column=21, rowspan=3, padx=(0, 4))

        # --- log -------------------------------------------------------------
        self.txt_log = tk.Text(logf, height=10, font=FONT, state="disabled", wrap="none")
        sb = ttk.Scrollbar(logf, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt_log.pack(fill="both", expand=True)
        self.txt_log.tag_configure("WARNING", foreground="#b36b00")
        self.txt_log.tag_configure("ERROR", foreground="#c00000")

    # ------------------------------------------------------------- log/threads
    def _ui(self, fn, *args):
        self.uiq.put((fn, args))

    def _drain_log(self):
        try:
            while True:
                fn, args = self.uiq.get_nowait()
                fn(*args)
        except queue.Empty:
            pass
        try:
            while True:
                rec = self.logq.get_nowait()
                self.txt_log.configure(state="normal")
                self.txt_log.insert("end", self._fmt(rec) + "\n", rec.levelname)
                self.txt_log.see("end")
                self.txt_log.configure(state="disabled")
        except queue.Empty:
            pass
        self.after(100, self._drain_log)

    def _fmt(self, rec):
        return logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S").format(rec)

    def _bg(self, fn, done=None):
        if self.busy:
            B.log.warning("Masih ada proses berjalan")
            return
        self.busy = True
        self.btn.configure(state="disabled")
        self.pb.start(12)

        def work():
            res, err = None, None
            try:
                res = fn()
            except Exception as e:  # noqa: BLE001 — apa pun, tombol harus kembali hidup
                err = e
                B.log.error("GAGAL: %s: %s", type(e).__name__, e)
            finally:
                self._ui(self._bg_end, done, res, err)
        threading.Thread(target=work, daemon=True).start()

    def _bg_end(self, done, res, err):
        self.busy = False
        self.btn.configure(state="normal")
        self.pb.stop()
        if done and err is None:
            done(res)

    # ------------------------------------------------------------- exports
    def _add_exports(self):
        paths = filedialog.askopenfilenames(title="Whole-network export", filetypes=[("CSV", "*.csv")])
        new = [p for p in paths if p not in self.exports and not self.tv_exp.exists(p)]
        for p in new:
            self.tv_exp.insert("", "end", iid=p, text=Path(p).name, values=("", "", "", "antri"))
        if new:
            self._load_exports(new)

    def _load_exports(self, paths):
        def job():
            out = {}
            for p in paths:
                self._ui(self.tv_exp.set, p, "status", "memuat…")
                try:
                    out[p] = B.load_export(p)
                    ex = out[p]
                    self._ui(lambda p=p, ex=ex: self.tv_exp.item(
                        p, values=(ex.ip, ex.tech, f"{len(ex.rows):,}", "siap")))
                except Exception as e:  # noqa: BLE001
                    B.log.error("%s: %s", Path(p).name, e)
                    self._ui(self.tv_exp.set, p, "status", "GAGAL")
            return out
        self._bg(job, lambda out: (self.exports.update(out), self._save_settings()))

    def _del_exports(self):
        for p in self.tv_exp.selection():
            self.tv_exp.delete(p)
            self.exports.pop(p, None)
        self._save_settings()

    def _reload_exports(self):
        paths = list(self.tv_exp.get_children())
        for p in paths:
            self.exports.pop(p, None)
        if paths:
            self._load_exports(paths)

    # ------------------------------------------------------------- libraries
    def _add_libs(self):
        for p in filedialog.askopenfilenames(title="Template XML PRS", filetypes=[("XML", "*.xml")]):
            if p not in [x[0] for x in self.libs]:
                self.libs.append([p, ""])
        self._refresh_libs()

    def _del_lib(self):
        sel = set(self.tv_lib.selection())
        self.libs = [x for i, x in enumerate(self.libs) if str(i) not in sel]
        self._refresh_libs()

    def _move_lib(self, d):
        sel = self.tv_lib.selection()
        if not sel:
            return
        i = int(sel[0])
        j = i + d
        if 0 <= j < len(self.libs):
            self.libs[i], self.libs[j] = self.libs[j], self.libs[i]
            self._refresh_libs()
            self.tv_lib.selection_set(str(j))

    def _set_lib_ip(self):
        ip = self.lib_ip.get().strip()
        for s in self.tv_lib.selection():
            self.libs[int(s)][1] = ip
        self._refresh_libs()

    def _refresh_libs(self):
        self.tv_lib.delete(*self.tv_lib.get_children())
        for i, (p, ip) in enumerate(self.libs):
            self.tv_lib.insert("", "end", iid=str(i), text=Path(p).name, values=(ip or "semua",))
        try:
            self.union_lib = B.load_library([p for p, _ in self.libs]) if self.libs else B.Library()
        except Exception as e:  # noqa: BLE001
            B.log.error("Pustaka: %s", e)
            self.union_lib = B.Library()
        self.rinjani = None                             # B.Rinjani (cache)
        self._refresh_kpi()
        self._save_settings()

    # ------------------------------------------------------------- Rinjani
    def _pick_rinjani(self):
        p = filedialog.askopenfilename(filetypes=[("Rinjani", "*.xlsx")])
        if p:
            self.rinjani_path.set(p)
            self._load_rinjani()

    def _load_rinjani(self):
        p, col = self.rinjani_path.get().strip(), self.cluster_col.get()
        if not p:
            self.rinjani = None
            return
        if self.busy:                                   # tunggu muat export selesai
            self.after(500, self._load_rinjani)
            return
        self.lbl_rj.configure(text="memuat…")

        def job():
            return B.load_rinjani(p, col)

        def done(rj):
            self.rinjani = rj
            self.lbl_rj.configure(text=f"{len(rj.tower_cluster):,} site | {len(rj.cluster_towers)} cluster")
            self._save_settings()
        self._bg(job, done)

    # ------------------------------------------------------------- KPI
    def _refresh_kpi(self):
        q = self.search.get().lower()
        t = self.tech.get()
        self.lb_avail.delete(0, "end")
        for n in self.union_lib.names(t):
            if q in n.lower() and n not in self.selected[t]:
                self.lb_avail.insert("end", n)
        self.lb_sel.delete(0, "end")
        for tech in ("4G", "5G"):
            for n in self.selected[tech]:
                self.lb_sel.insert("end", f"{tech} | {n}")
        self._refresh_presets()

    def _add_kpi(self):
        t = self.tech.get()
        for i in self.lb_avail.curselection():
            n = self.lb_avail.get(i)
            if n not in self.selected[t]:
                self.selected[t].append(n)
        self._refresh_kpi()
        self._save_settings()

    def _del_kpi(self):
        for i in self.lb_sel.curselection():
            tech, _, n = self.lb_sel.get(i).partition(" | ")
            if n in self.selected[tech]:
                self.selected[tech].remove(n)
        self._refresh_kpi()
        self._save_settings()

    def _clear_kpi(self):
        self.selected = {"4G": [], "5G": []}
        self._refresh_kpi()
        self._save_settings()

    def _presets(self):
        try:
            return json.loads(PRESETS.read_text(encoding="utf-8"))
        except (FileNotFoundError, json.JSONDecodeError):
            return {}

    def _refresh_presets(self):
        self.cb_preset.configure(values=list(self._presets()))

    def _apply_preset(self):
        p = self._presets().get(self.preset.get())
        if not p:
            return
        miss = []
        for tech, names in p.items():
            for n in names:
                if self.union_lib.get(tech, n) is None:
                    miss.append(f"{tech}:{n}")
                elif n not in self.selected.setdefault(tech, []):
                    self.selected[tech].append(n)
        if miss:
            B.log.warning("Preset '%s': tidak ada di pustaka aktif: %s", self.preset.get(), miss)
        self._refresh_kpi()
        self._save_settings()

    def _save_preset(self):
        name = _ask_string(self, "Nama preset", "Simpan KPI terpilih sebagai preset:")
        if not name:
            return
        p = self._presets()
        p[name] = {t: list(n) for t, n in self.selected.items() if n}
        PRESETS.write_text(json.dumps(p, indent=2, ensure_ascii=False), encoding="utf-8")
        B.log.info("Preset '%s' disimpan (%s)", name, PRESETS.name)
        self._refresh_presets()

    # ------------------------------------------------------------- sites
    def _sites(self):
        return [s.split(",")[0].split("\t")[0].strip() for s in self.txt_sites.get("1.0", "end").splitlines()
                if s.strip()]

    def _count_sites(self, _e=None):
        self.txt_sites.edit_modified(False)
        self.lbl_nsite.configure(text=f"{len(set(x.upper() for x in self._sites()))} site")

    def _import_sites(self):
        p = filedialog.askopenfilename(filetypes=[("Daftar site", "*.txt *.csv *.xlsx")])
        if not p:
            return
        sites = []
        if p.lower().endswith(".xlsx"):
            try:
                from openpyxl import load_workbook
            except ImportError:
                messagebox.showerror("openpyxl", "openpyxl belum terpasang untuk impor .xlsx")
                return
            wb = load_workbook(p, read_only=True, data_only=True)
            for ws in wb.worksheets:
                rows = ws.iter_rows(values_only=True)
                hdr = [str(h or "").strip().lower() for h in next(rows, [])]
                col = next((hdr.index(c) for c in ("site id xl", "site id", "siteid", "site_id", "tower id",
                                                    "new xl id") if c in hdr), None)
                if col is None:
                    continue
                sites = [str(r[col]).strip() for r in rows if r and col < len(r) and r[col]]
                B.log.info("Impor %s: sheet '%s' kolom '%s' -> %d site", Path(p).name, ws.title, hdr[col], len(sites))
                break
            if not sites:
                B.log.error("%s: tidak ada kolom Site ID / Tower ID / New XL ID", Path(p).name)
                return
        else:
            with open(p, encoding="utf-8-sig") as f:
                sites = [l.split(",")[0].split("\t")[0].strip() for l in f if l.strip()]
        self.txt_sites.insert("end", ("\n" if self.txt_sites.get("1.0", "end").strip() else "") + "\n".join(sites))
        self._count_sites()

    # ------------------------------------------------------------- run
    def _generate(self):
        sites = self._sites()
        sel = {t: list(n) for t, n in self.selected.items() if n}
        if self.v["mode"].get() == "view":
            return self._generate_view(sel)
        if not sites:
            B.log.error("Daftar site kosong")
            return
        if not sel:
            B.log.error("Belum ada KPI dipilih")
            return
        if not self.libs:
            B.log.error("Belum ada pustaka KPI (template XML)")
            return
        pending = [p for p in self.tv_exp.get_children() if p not in self.exports]
        if pending:
            B.log.error("Export belum siap dimuat: %s", [Path(p).name for p in pending])
            return
        for k in ("begin", "end"):
            try:
                datetime.strptime(self.v[k].get().strip(), "%Y-%m-%d %H:%M")
            except ValueError:
                B.log.error("Format tanggal '%s' harus YYYY-MM-DD HH:MM", self.v[k].get())
                return
        self._save_settings()
        # semua nilai Tk dibaca DI SINI (thread UI); thread pekerja tidak boleh menyentuh Tk
        v = {k: x.get() for k, x in self.v.items()}
        catalog = self.catalog.get().strip() or None
        libs = [(p, ip) for p, ip in self.libs]
        exports = list(self.exports.values())
        rinjani = self.rinjani
        if any(B.CLUSTER_RE.match(x) for x in sites) and rinjani is None:
            B.log.error("Ada nama cluster di daftar site, tapi Rinjani belum dimuat")
            return
        B.log.info("=" * 70)
        B.log.info("Mulai: %d baris masukan (site/ID lama/cluster), KPI %s", len(sites), {t: len(n) for t, n in sel.items()})

        def job():
            return B.run(libs, None, sites, sel, v["out"], v["label"],
                         v["begin"].strip(), v["end"].strip(), v["mode"], v["siblings"], v["dual"],
                         set(v["bands"].split()) or None, v["drop_inactive"], catalog, exports=exports,
                         rinjani=rinjani)

        def done(res):
            written, rep = res
            B.log.info("Selesai: %d XML -> %s", len(written), v["out"])
        self._bg(job, done)

    def _generate_view(self, sel):
        if not sel:
            B.log.error("Belum ada KPI dipilih")
            return
        if not self.libs:
            B.log.error("Belum ada pustaka KPI (template XML)")
            return
        groups = self.v["groups"].get().replace(",", " ").split()
        v = {k: x.get() for k, x in self.v.items()}
        libs = [(p, ip) for p, ip in self.libs]
        catalog = self.catalog.get().strip() or None
        self._save_settings()
        B.log.info("=" * 70)
        B.log.info("Mode view: grup %s, KPI %s", groups, {t: len(n) for t, n in sel.items()})

        def job():
            return B.run_view(libs, sel, groups, v["out"], v["label"], v["begin"].strip(), v["end"].strip(),
                              v["grain"].upper(), "WEB_YESTERDAY" if v["yesterday"] else "SPECIFIED",
                              v["ip"].strip() or None, v["siblings"], catalog)
        self._bg(job, lambda p: B.log.info("Selesai: %s", p))

    def _pick(self, var, types):
        p = filedialog.askopenfilename(filetypes=types)
        if p:
            var.set(p)
            self._save_settings()

    def _pick_out(self):
        p = filedialog.askdirectory()
        if p:
            self.v["out"].set(p)
            self._save_settings()

    # ------------------------------------------------------------- settings
    def _save_settings(self):
        try:
            d = {"exports": list(self.tv_exp.get_children()), "libs": self.libs,
                 "catalog": self.catalog.get(), "selected": self.selected,
                 "rinjani": self.rinjani_path.get(), "cluster_col": self.cluster_col.get(),
                 "opts": {k: x.get() for k, x in self.v.items() if k not in ("begin", "end")}}
            SETTINGS.write_text(json.dumps(d, indent=2, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass

    def _load_settings(self):
        try:
            d = json.loads(SETTINGS.read_text(encoding="utf-8"))
        except (FileNotFoundError, json.JSONDecodeError):
            return
        for k, val in d.get("opts", {}).items():
            if k in self.v:
                self.v[k].set(val)
        self.catalog.set(d.get("catalog", ""))
        self.cluster_col.set(d.get("cluster_col", "HTI Cluster Name"))
        if d.get("rinjani") and Path(d["rinjani"]).exists():
            self.rinjani_path.set(d["rinjani"])
            self.after(50, self._load_rinjani)
        self.libs = [x for x in d.get("libs", []) if Path(x[0]).exists()]
        self.selected = {"4G": [], "5G": [], **d.get("selected", {})}
        self._refresh_libs()
        exps = [p for p in d.get("exports", []) if Path(p).exists()]
        for p in exps:
            self.tv_exp.insert("", "end", iid=p, text=Path(p).name, values=("", "", "", "antri"))
        if exps:
            self._load_exports(exps)


def _ask_string(parent, title, prompt):
    from tkinter import simpledialog
    return simpledialog.askstring(title, prompt, parent=parent)


def main():
    root = tk.Tk()
    root.title("Template PRS (XML) — request KPI per site")
    root.geometry("1280x760")
    PrsXmlFrame(root).pack(fill="both", expand=True)
    root.mainloop()


if __name__ == "__main__":
    main()
