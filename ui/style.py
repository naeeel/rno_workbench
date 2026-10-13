"""
ui/style.py — token desain RNO Workbench (mengikuti canvas "Preview F2").

Warna, tipe, dan komponen kecil (kartu, bilah tab, kartu angka, tombol) untuk
Tkinter. Font IBM Plex dipakai bila terpasang; bila tidak, jatuh ke Segoe UI /
Cascadia Mono / Consolas yang ada di Windows 10/11 — tidak pernah diam-diam
memakai font acak Tk.
"""
from __future__ import annotations

import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk

BG, PANEL, INK, SUB, LINE, HEAD = "#EEF0F3", "#FFFFFF", "#1B1F24", "#4B5563", "#D5DAE1", "#F7F8FA"
ACC, ACC_DARK = "#1D5FD1", "#123F8F"
OK, OK_BG = "#1F7A3A", "#E6F4EA"
WARN, WARN_BG = "#8A5300", "#FFF4DB"
ERR, ERR_BG = "#B42318", "#FDECEC"
LOG_BG, LOG_FG, LOG_DIM, LOG_LINE = "#161A20", "#E6E9EE", "#8B95A1", "#2B313A"
LOG_INFO, LOG_WARN, LOG_ERR = "#7FB2FF", "#F2C14E", "#FF8A80"
STATUS = {  # teks status -> (warna teks, warna latar baris)
    # lulus cukup teks hijau; latar berwarna disimpan untuk yang perlu perhatian
    "LULUS": (OK, PANEL), "selesai": (OK, PANEL), "masuk": (OK, PANEL), "PASS": (OK, PANEL),
    "GAGAL": (ERR, ERR_BG), "gagal": (ERR, ERR_BG), "ambigu": (ERR, ERR_BG), "FAIL": (ERR, ERR_BG),
    "DATA_TIDAK_LENGKAP": (WARN, WARN_BG), "antri": (SUB, PANEL), "INFO": (SUB, PANEL),
    "PENDING": (WARN, WARN_BG),
}
F = {}


def _pick(cands, size, weight="normal"):
    have = set(tkfont.families())
    fam = next((c for c in cands if c in have), cands[-1])
    return (fam, size, weight) if weight != "normal" else (fam, size)


def apply(root: tk.Tk) -> None:
    sans = ["IBM Plex Sans", "Segoe UI", "DejaVu Sans"]
    mono = ["IBM Plex Mono", "Cascadia Mono", "Consolas", "DejaVu Sans Mono"]
    F.update(body=_pick(sans, 10), small=_pick(sans, 9), bold=_pick(sans, 10, "bold"),
             title=_pick(sans, 13, "bold"), stat=_pick(sans, 17, "bold"), h2=_pick(sans, 10, "bold"),
             mono=_pick(mono, 9), mono_small=_pick(mono, 9))
    root.configure(bg=BG)
    root.option_add("*Font", F["body"])
    s = ttk.Style(root)
    s.theme_use("clam")
    s.configure(".", background=BG, foreground=INK, font=F["body"], bordercolor=LINE, focuscolor=ACC)
    s.configure("TFrame", background=BG)
    s.configure("Panel.TFrame", background=PANEL)
    s.configure("TLabel", background=BG, foreground=INK)
    s.configure("Panel.TLabel", background=PANEL)
    s.configure("Sub.TLabel", background=BG, foreground=SUB, font=F["small"])
    s.configure("PanelSub.TLabel", background=PANEL, foreground=SUB, font=F["small"])
    s.configure("Head.TLabel", background=PANEL, foreground=INK, font=F["h2"])
    s.configure("TEntry", fieldbackground=PANEL, bordercolor="#B8C0CA", lightcolor="#B8C0CA",
                darkcolor="#B8C0CA", padding=4)
    s.configure("TButton", background=PANEL, foreground=INK, bordercolor="#B8C0CA", lightcolor=PANEL,
                darkcolor=PANEL, padding=(12, 5), relief="flat")
    s.map("TButton", background=[("active", HEAD), ("pressed", LINE)])
    s.configure("Primary.TButton", background=ACC, foreground="#FFFFFF", bordercolor=ACC, lightcolor=ACC,
                darkcolor=ACC, font=F["bold"])
    s.map("Primary.TButton", background=[("active", ACC_DARK), ("pressed", ACC_DARK)])
    s.configure("Log.TButton", background=LOG_BG, foreground="#C9D1DA", bordercolor="#3A424D",
                lightcolor=LOG_BG, darkcolor=LOG_BG, padding=(10, 2))
    s.map("Log.TButton", background=[("active", "#232A33")])
    s.configure("Treeview", background=PANEL, fieldbackground=PANEL, foreground=INK, rowheight=24,
                bordercolor=LINE, font=F["body"])
    s.configure("Treeview.Heading", background=HEAD, foreground=SUB, font=F["h2"], relief="flat",
                bordercolor=LINE, padding=(6, 4))
    s.map("Treeview", background=[("selected", "#DCE7FB")], foreground=[("selected", INK)])
    s.map("Treeview.Heading", background=[("active", "#EEF1F5")])
    s.configure("TCheckbutton", background=BG)
    s.configure("TCombobox", fieldbackground=PANEL, padding=3)
    s.configure("Vertical.TScrollbar", background=HEAD, troughcolor=PANEL, bordercolor=LINE, arrowsize=12)
    s.configure("TPanedwindow", background=BG)
    s.configure("TNotebook", background=BG, borderwidth=0)
    s.configure("TNotebook.Tab", background=BG, padding=(12, 5))


def tag_status(tv: ttk.Treeview) -> None:
    for k, (fg, bg) in STATUS.items():
        tv.tag_configure(k, foreground=fg, background=bg)


class Card(tk.Frame):
    """Panel putih berbingkai 1 px dengan judul; isi ditaruh di .body."""
    def __init__(self, parent, title: str, right=None, **kw):
        super().__init__(parent, bg=PANEL, highlightthickness=1, highlightbackground=LINE, **kw)
        head = tk.Frame(self, bg=PANEL)
        head.pack(fill="x")
        self.title = tk.Label(head, text=title, bg=PANEL, fg=INK, font=F["h2"], anchor="w")
        self.title.pack(side="left", padx=12, pady=7)
        self.right = tk.Frame(head, bg=PANEL)
        self.right.pack(side="right", padx=8)
        tk.Frame(self, bg=LINE, height=1).pack(fill="x")
        self.body = tk.Frame(self, bg=PANEL)
        self.body.pack(fill="both", expand=True)


class Stat(tk.Frame):
    """Kartu angka: label kecil, angka besar, keterangan."""
    def __init__(self, parent, label: str, color=INK):
        super().__init__(parent, bg=PANEL, highlightthickness=1, highlightbackground=LINE)
        tk.Label(self, text=label, bg=PANEL, fg=SUB, font=F["small"], anchor="w").pack(fill="x", padx=12, pady=(8, 0))
        self.val = tk.Label(self, text="–", bg=PANEL, fg=color, font=F["stat"], anchor="w")
        self.val.pack(fill="x", padx=12)
        self.sub = tk.Label(self, text="", bg=PANEL, fg=SUB, font=F["small"], anchor="w")
        self.sub.pack(fill="x", padx=12, pady=(0, 8))

    def set(self, value, sub=""):
        self.val.configure(text=value)
        self.sub.configure(text=sub)


class TabBar(tk.Frame):
    """Bilah tab datar dengan garis bawah biru pada tab aktif (pengganti ttk.Notebook)."""
    def __init__(self, parent, on_select):
        super().__init__(parent, bg=PANEL)
        self.on_select, self.tabs, self.current = on_select, {}, None
        tk.Frame(parent, bg=LINE, height=1).pack(side="top", fill="x")

    def add(self, name: str):
        f = tk.Frame(self, bg=PANEL, cursor="hand2")
        f.pack(side="left", padx=(8 if not self.tabs else 2, 2))
        lbl = tk.Label(f, text=name, bg=PANEL, fg=SUB, font=F["body"], padx=12, pady=8)
        lbl.pack()
        bar = tk.Frame(f, bg=PANEL, height=3)
        bar.pack(fill="x")
        for w in (f, lbl):
            w.bind("<Button-1>", lambda e, n=name: self.select(n))
        self.tabs[name] = (lbl, bar)

    def select(self, name: str):
        for n, (lbl, bar) in self.tabs.items():
            on = n == name
            lbl.configure(fg=INK if on else SUB, font=F["bold"] if on else F["body"])
            bar.configure(bg=ACC if on else PANEL)
        self.current = name
        self.on_select(name)
