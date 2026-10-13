from core.theme import *  # noqa: F401,F403
from core.theme import excel_styles  # noqa: F401
import tkinter as tk
from tkinter import ttk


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
