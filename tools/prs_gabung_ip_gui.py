#!/usr/bin/env python3
"""
prs_gabung_ip_gui.py — antarmuka untuk prs_gabung_ip.py (letakkan kedua berkas di folder yang sama).

    python prs_gabung_ip_gui.py

Alur: tambah zip/xlsx/csv hasil export PRS (boleh dari beberapa IP) → cek IP yang terdeteksi per
berkas (ubah bila perlu) → opsional whole-network untuk IP per site → Gabungkan.
Semua pekerjaan berjalan di latar; log selalu tampil di bawah.
"""
from __future__ import annotations

import json
import logging
import os
import queue
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, font as tkfont, ttk

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import prs_gabung_ip as G  # noqa: E402

SETTINGS = HERE / "prs_gabung_ip_gui.json"
BG, PANEL, INK, SUB, LINE, HEAD = "#EEF0F3", "#FFFFFF", "#1B1F24", "#4B5563", "#D5DAE1", "#F7F8FA"
ACC, ACC_DARK, OK, WARN, ERR = "#1D5FD1", "#123F8F", "#1F7A3A", "#8A5300", "#B42318"
LOG_BG, LOG_FG = "#161A20", "#E6E9EE"


def _font(cands, size, weight="normal"):
    fam = next((c for c in cands if c in set(tkfont.families())), cands[-1])
    return (fam, size, weight) if weight != "normal" else (fam, size)


class QH(logging.Handler):
    def __init__(self, q):
        super().__init__()
        self.q = q

    def emit(self, r):
        self.q.put(("log", r.levelname, self.format(r)))


class Card(tk.Frame):
    def __init__(self, parent, title):
        super().__init__(parent, bg=PANEL, highlightthickness=1, highlightbackground=LINE)
        h = tk.Frame(self, bg=PANEL)
        h.pack(fill="x")
        tk.Label(h, text=title, bg=PANEL, fg=INK, font=App.F["h2"]).pack(side="left", padx=12, pady=7)
        self.right = tk.Frame(h, bg=PANEL)
        self.right.pack(side="right", padx=8)
        tk.Frame(self, bg=LINE, height=1).pack(fill="x")
        self.body = tk.Frame(self, bg=PANEL)
        self.body.pack(fill="both", expand=True)


def tree(parent, cols, widths, height=8):
    f = tk.Frame(parent, bg=PANEL)
    tv = ttk.Treeview(f, columns=cols, show="headings", height=height)
    for c in cols:
        tv.heading(c, text=c, anchor="w")
        tv.column(c, width=widths.get(c, 100), anchor="w", stretch=True)
    sb = ttk.Scrollbar(f, command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    tv.pack(fill="both", expand=True)
    tv.tag_configure("warn", foreground=WARN, background="#FFF4DB")
    tv.tag_configure("err", foreground=ERR, background="#FDECEC")
    return f, tv


class App(tk.Tk):
    F: dict = {}

    def __init__(self):
        super().__init__()
        self.title("Gabung PRS lintas IP")
        self.geometry("1280x820")
        self.configure(bg=BG)
        sans, mono = ["IBM Plex Sans", "Segoe UI", "DejaVu Sans"], ["IBM Plex Mono", "Cascadia Mono", "Consolas", "DejaVu Sans Mono"]
        App.F.update(body=_font(sans, 10), small=_font(sans, 9), h2=_font(sans, 10, "bold"),
                     title=_font(sans, 13, "bold"), mono=_font(mono, 9), bold=_font(sans, 10, "bold"))
        self.option_add("*Font", App.F["body"])
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", background=BG, foreground=INK, bordercolor=LINE)
        st.configure("TButton", background=PANEL, bordercolor="#B8C0CA", padding=(12, 5), relief="flat")
        st.map("TButton", background=[("active", HEAD)])
        st.configure("Primary.TButton", background=ACC, foreground="#FFFFFF", bordercolor=ACC, font=App.F["bold"])
        st.map("Primary.TButton", background=[("active", ACC_DARK), ("disabled", "#9DB6E6")])
        st.configure("Treeview", background=PANEL, fieldbackground=PANEL, rowheight=24, bordercolor=LINE)
        st.configure("Treeview.Heading", background=HEAD, foreground=SUB, font=App.F["h2"], relief="flat")
        st.map("Treeview", background=[("selected", "#DCE7FB")], foreground=[("selected", INK)])
        st.configure("Log.TButton", background=LOG_BG, foreground="#C9D1DA", bordercolor="#3A424D", padding=(10, 2))

        self.q = queue.Queue()
        h = QH(self.q)
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S"))
        G.log.addHandler(h)
        G.log.setLevel(logging.INFO)
        G.log.propagate = False
        self.files: dict[str, dict] = {}       # path -> info
        self.wholenet: list[str] = []
        self.tower_ip: dict = {}
        self.busy = False
        self.s = self._load()
        self._build()
        self.after(100, self._drain)

    # ── tampilan ────────────────────────────────────────────────────────
    def _build(self):
        top = tk.Frame(self, bg=PANEL)
        top.pack(fill="x")
        tk.Label(top, text="Gabung PRS lintas IP", bg=PANEL, fg=INK, font=App.F["title"]).pack(side="left", padx=(18, 12), pady=9)
        tk.Label(top, text="zip / xlsx / csv export PRS → CSV utuh per sub-report", bg=PANEL, fg=SUB,
                 font=App.F["mono"]).pack(side="left")
        self.dot = tk.Canvas(top, width=10, height=10, bg=PANEL, highlightthickness=0)
        self.dot.create_oval(1, 1, 9, 9, fill=OK, outline="", tags="d")
        self.dot.pack(side="right", padx=(0, 18))
        tk.Frame(self, bg=LINE, height=1).pack(fill="x")

        pw = tk.PanedWindow(self, orient="vertical", bg=BG, sashwidth=5, bd=0)
        pw.pack(fill="both", expand=True)
        main = tk.Frame(pw, bg=BG, padx=18, pady=14)
        pw.add(main, stretch="always")

        row = tk.Frame(main, bg=BG)
        row.pack(fill="x", pady=(0, 10))
        ttk.Button(row, text="Tambah berkas…", command=self._add_files).pack(side="left")
        ttk.Button(row, text="Tambah folder…", command=self._add_folder).pack(side="left", padx=6)
        ttk.Button(row, text="Hapus terpilih", command=self._remove).pack(side="left")
        ttk.Button(row, text="Kosongkan", command=self._clear).pack(side="left", padx=6)
        tk.Label(row, text="IP untuk berkas terpilih", bg=BG, fg=SUB, font=App.F["small"]).pack(side="left", padx=(18, 4))
        self.ip_var = tk.StringVar(value="auto")
        ttk.Combobox(row, textvariable=self.ip_var, values=["auto", "69", "197"], width=6, state="readonly").pack(side="left")
        ttk.Button(row, text="Terapkan", command=self._apply_ip).pack(side="left", padx=6)

        c1 = Card(main, "Berkas masuk")
        c1.pack(fill="both", expand=True)
        self.wn_lbl = tk.Label(c1.right, text="whole-network: –", bg=PANEL, fg=SUB, font=App.F["small"])
        self.wn_lbl.pack(side="left", padx=6)
        ttk.Button(c1.right, text="Whole-network…", command=self._add_wholenet).pack(side="left")
        f, self.tv = tree(c1.body, ("berkas", "sub-report", "report", "IP terdeteksi", "IP dipakai", "baris", "site", "catatan"),
                          {"berkas": 330, "sub-report": 190, "report": 190, "IP terdeteksi": 95, "IP dipakai": 85,
                           "baris": 70, "site": 55, "catatan": 260}, 9)
        f.pack(fill="both", expand=True)

        c2 = Card(main, "Keluaran")
        c2.pack(fill="x", pady=(10, 10))
        g = tk.Frame(c2.body, bg=PANEL, padx=12, pady=10)
        g.pack(fill="x")
        self.out_var = tk.StringVar(value=self.s.get("out_dir", str(Path.home())))
        tk.Label(g, text="Folder", bg=PANEL, fg=SUB, font=App.F["small"]).pack(side="left")
        ttk.Entry(g, textvariable=self.out_var, width=70, font=App.F["mono"]).pack(side="left", padx=8)
        ttk.Button(g, text="…", width=3, command=self._pick_out).pack(side="left")
        self.btn = ttk.Button(g, text="Gabungkan", style="Primary.TButton", command=self._run)
        self.btn.pack(side="left", padx=(14, 6))
        ttk.Button(g, text="Buka folder", command=lambda: self._open(self.out_var.get())).pack(side="left")
        self.out_lbl = tk.Label(g, text="", bg=PANEL, fg=OK, font=App.F["mono"])
        self.out_lbl.pack(side="left", padx=10)
        g2 = tk.Frame(c2.body, bg=PANEL, padx=12, pady=(0))
        g2.pack(fill="x", pady=(0, 10))
        tk.Label(g2, text="Hanya site (opsional)", bg=PANEL, fg=SUB, font=App.F["small"]).pack(side="left", anchor="n")
        self.site_txt = tk.Text(g2, height=3, width=60, font=App.F["mono"], bd=1, relief="solid",
                                highlightthickness=0)
        self.site_txt.pack(side="left", padx=8)
        self.site_txt.insert("1.0", self.s.get("sites", ""))
        tk.Label(g2, text="Tower ID / potongan (CBI-0545),\npisah baris, koma, atau spasi", bg=PANEL, fg=SUB,
                 font=App.F["small"], justify="left").pack(side="left", anchor="n")


        c3 = Card(main, "Hasil per sub-report")
        c3.pack(fill="both", expand=True)
        f3, self.tv_res = tree(c3.body, ("sub-report", "IP", "baris", "ganda dibuang", "site di >1 IP", "kolom beda"),
                               {"sub-report": 220, "IP": 110, "baris": 80, "ganda dibuang": 110, "site di >1 IP": 260,
                                "kolom beda": 380}, 5)
        f3.pack(fill="both", expand=True)

        logf = tk.Frame(pw, bg=LOG_BG)
        pw.add(logf, height=180, stretch="never")
        hh = tk.Frame(logf, bg=LOG_BG)
        hh.pack(fill="x")
        tk.Label(hh, text="Log", bg=LOG_BG, fg="#C9D1DA", font=App.F["h2"]).pack(side="left", padx=18, pady=5)
        ttk.Button(hh, text="Salin", style="Log.TButton", command=self._copy_log).pack(side="right", padx=18)
        self.txt = tk.Text(logf, bg=LOG_BG, fg=LOG_FG, font=App.F["mono"], bd=0, padx=18, pady=6, wrap="none",
                           state="disabled")
        self.txt.tag_configure("WARNING", foreground="#F2C14E")
        self.txt.tag_configure("ERROR", foreground="#FF8A80")
        self.txt.pack(fill="both", expand=True)

    # ── utilitas ────────────────────────────────────────────────────────
    def _load(self):
        try:
            return json.loads(SETTINGS.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def _save(self):
        try:
            SETTINGS.write_text(json.dumps(self.s, indent=1), encoding="utf-8")
        except OSError:
            pass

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
                    rest[0](*rest[1])
        except queue.Empty:
            pass
        self.after(100, self._drain)

    def _bg(self, fn, done=None):
        if self.busy:
            G.log.warning("masih ada proses berjalan")
            return
        self.busy = True
        self.btn.state(["disabled"])
        self.dot.itemconfigure("d", fill=WARN)

        def work():
            try:
                r = fn()
                if done:
                    self.q.put(("call", done, (r,)))
            except Exception as e:  # noqa: BLE001
                G.log.exception("galat: %s", e)
            finally:
                self.q.put(("call", self._idle, ()))
        threading.Thread(target=work, daemon=True).start()

    def _idle(self):
        self.busy = False
        self.btn.state(["!disabled"])
        self.dot.itemconfigure("d", fill=OK)

    def _copy_log(self):
        self.clipboard_clear()
        self.clipboard_append(self.txt.get("1.0", "end"))

    def _open(self, p):
        try:
            os.startfile(p)  # type: ignore[attr-defined]
        except (AttributeError, OSError):
            G.log.info("folder: %s", p)

    # ── berkas masuk ────────────────────────────────────────────────────
    def _add_files(self):
        ps = filedialog.askopenfilenames(initialdir=self.s.get("in_dir"),
                                         filetypes=[("Export PRS", "*.zip *.xlsx *.csv"), ("Semua", "*.*")])
        if ps:
            self.s["in_dir"] = str(Path(ps[0]).parent)
            self._scan([Path(p) for p in ps])

    def _add_folder(self):
        d = filedialog.askdirectory(initialdir=self.s.get("in_dir"))
        if d:
            self.s["in_dir"] = d
            self._scan(G.kumpulkan([d]))

    def _add_wholenet(self):
        ps = filedialog.askopenfilenames(initialdir=self.s.get("wn_dir"), filetypes=[("Whole-network", "*.csv")])
        if not ps:
            return
        self.s["wn_dir"] = str(Path(ps[0]).parent)
        self.wholenet = list(ps)

        def work():
            return G.load_wholenet(self.wholenet)

        def done(m):
            self.tower_ip = m
            self.wn_lbl.configure(text=f"whole-network: {len(self.wholenet)} berkas · {len(m):,} tower")
            self._refresh()
        self._bg(work, done)

    def _scan(self, paths):
        paths = [p for p in paths if str(p) not in self.files and not p.name.startswith("PRS_Gabungan_")
                 and not p.name.endswith("_Ringkasan.csv")]
        if not paths:
            return

        def work():
            out = {}
            for p in paths:
                try:
                    subs = G.read_any(p)
                    info = {"subs": [], "error": ""}
                    for sub, df, rep, asal in subs:
                        ne = G._pick(df.columns, G.NE_COLS)
                        towers = set(df[ne].astype(str).str.extract(G.TAG)[0].dropna()) if ne else set()
                        info["subs"].append({"sub": sub, "rep": rep, "rows": len(df), "towers": towers,
                                             "merged": "Source_IP" in df.columns or "Tower ID" in df.columns})
                    info["ip_det"] = G.detect_ip(p, info["subs"][0]["rep"] if info["subs"] else "", {})
                    G.log.info("%s: %d sub-report, IP %s", p.name, len(info["subs"]), info["ip_det"])
                except Exception as e:  # noqa: BLE001
                    info = {"subs": [], "error": str(e), "ip_det": "?"}
                    G.log.error("%s: %s", p.name, e)
                info["ip_set"] = "auto"
                out[str(p)] = info
            return out

        def done(res):
            self.files.update(res)
            self._save()
            self._refresh()
        self._bg(work, done)

    def _refresh(self):
        self.tv.delete(*self.tv.get_children())
        for p, inf in self.files.items():
            name = Path(p).name
            if inf["error"]:
                self.tv.insert("", "end", iid=p, values=(name, "", "", "", "", "", "", inf["error"]), tags=("err",))
                continue
            for i, s in enumerate(inf["subs"]):
                det = inf["ip_det"]
                pakai = inf["ip_set"] if inf["ip_set"] != "auto" else det
                note, tag = "", ()
                if s["merged"]:
                    note, tag = "sudah hasil gabungan — dilewati", ("warn",)
                elif pakai == "?" and self.tower_ip:
                    ips = sorted({self.tower_ip.get(t) for t in s["towers"]} - {None})
                    pakai = "/".join(ips) + " (whole-network)" if ips else "?"
                if pakai == "?" and not note:
                    note, tag = "IP tidak terbaca — pilih IP atau tambah whole-network", ("warn",)
                self.tv.insert("", "end", iid=f"{p}::{i}", values=(name if i == 0 else "", s["sub"], s["rep"], det,
                                                                  pakai, f"{s['rows']:,}", len(s["towers"]), note),
                               tags=tag)

    def _selected_paths(self):
        return sorted({iid.split("::")[0] for iid in self.tv.selection()})

    def _remove(self):
        for p in self._selected_paths():
            self.files.pop(p, None)
        self._refresh()

    def _clear(self):
        self.files.clear()
        self._refresh()
        self.tv_res.delete(*self.tv_res.get_children())

    def _apply_ip(self):
        sel = self._selected_paths()
        if not sel:
            G.log.warning("pilih baris berkas dulu")
            return
        for p in sel:
            self.files[p]["ip_set"] = self.ip_var.get()
            G.log.info("%s: IP → %s", Path(p).name, self.ip_var.get())
        self._refresh()

    # ── gabung ──────────────────────────────────────────────────────────
    def _pick_out(self):
        d = filedialog.askdirectory(initialdir=self.out_var.get())
        if d:
            self.out_var.set(d)

    def _run(self):
        ok = {p: i for p, i in self.files.items() if not i["error"]}
        if not ok:
            G.log.warning("belum ada berkas yang terbaca")
            return
        out_dir = Path(self.out_var.get())
        self.s["out_dir"] = str(out_dir)
        raw = self.site_txt.get("1.0", "end").strip()
        sites = [t for t in raw.replace(",", " ").split() if t]
        self.s["sites"] = raw
        self._save()
        if sites:
            G.log.info("hanya %d site: %s%s", len(sites), ", ".join(sites[:8]), " …" if len(sites) > 8 else "")
        tanpa_ip = [Path(p).name for p, i in ok.items() if i["ip_set"] == "auto" and i.get("ip_det") == "?"]
        if tanpa_ip and not self.wholenet:
            G.log.warning("%d berkas tanpa IP (baris ganda tidak bisa dipilih menurut IP rumah site): %s — pilih IP lalu Terapkan, atau tambah "
                          "whole-network", len(tanpa_ip), ", ".join(tanpa_ip[:3]))
        out = out_dir / f"PRS_Gabungan_{datetime.now():%Y%m%d_%H%M%S}"
        override = {Path(p).name: i["ip_set"] for p, i in ok.items() if i["ip_set"] != "auto"}
        G.log.info("=" * 70)
        G.log.info("gabung %d berkas → %s", len(ok), out)


        def work():
            out_dir.mkdir(parents=True, exist_ok=True)
            return G.run(list(ok), out, override, self.wholenet, sites)

        def done(res):
            path, ring = res
            self.tv_res.delete(*self.tv_res.get_children())
            if path is None:
                self.out_lbl.configure(text="gagal — lihat log", fg=ERR)
                return
            self.out_lbl.configure(text=f"{Path(path).name} …", fg=OK)
            g = ring[ring["Berkas"].isin(["(gabungan)"]) | ring["Sub-report"].eq("(filter site)")] if "Berkas" in ring else ring
            for _, r in g.fillna("").iterrows():
                dua = str(r.get("Site di >1 IP", "") or "")
                beda = str(r.get("Kolom beda", "") or "")
                tag = ("warn",) if (dua and dua != "nan") or (beda and beda != "nan") else ()
                self.tv_res.insert("", "end", values=(r["Sub-report"], r["IP"], f"{int(r['Baris']):,}",
                                                      int(r.get("Ganda dibuang", 0) or 0),
                                                      "" if dua == "nan" else dua, "" if beda == "nan" else beda),
                                   tags=tag)
        self._bg(work, done)


def main():
    App().mainloop()


if __name__ == "__main__":
    main()
