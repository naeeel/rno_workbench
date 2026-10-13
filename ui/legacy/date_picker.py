# [F1] dipindah dari ssh_app/date_picker.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
date_picker.py — pemilih tanggal berbentuk kalender, tanpa dependensi
======================================================================

Dibangun di atas Tkinter biasa, bukan tkcalendar: satu paket lagi berarti
satu pemasangan lagi di tiap komputer, dan yang dibutuhkan di sini sederhana.

Yang membedakannya dari pemilih tanggal biasa: batas `minimum` dan `maximum`
diambil dari rentang tanggal yang benar-benar ADA di arsip. Tanggal di luar
itu digambar redup dan tidak bisa diklik — jadi pengguna tidak bisa memilih
rentang yang pasti kosong, yang selama ini jadi sumber hasil kosong tanpa
sebab yang jelas.
"""

from __future__ import annotations

import calendar
from datetime import date, timedelta

import tkinter as tk

from ui.legacy import theme as T

HARI = ["Sn", "Sl", "Rb", "Km", "Jm", "Sb", "Mg"]
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
         "Agustus", "September", "Oktober", "November", "Desember"]


def parse_date(text: str) -> date | None:
    text = (text or "").strip()[:10]
    try:
        return date.fromisoformat(text)
    except ValueError:
        return None


class DateEntry(tk.Frame):
    """
    Kotak isian tanggal + tombol kalender. Tanggalnya tetap bisa diketik
    langsung (YYYY-MM-DD) untuk yang lebih cepat mengetik.
    """

    def __init__(self, master, textvariable: tk.StringVar, width: int = 11,
                 on_change=None):
        super().__init__(master, bg=T.BG_CARD)
        self.var = textvariable
        self.on_change = on_change
        self.minimum: date | None = None
        self.maximum: date | None = None
        self._popup: tk.Toplevel | None = None

        self.entry = tk.Entry(self, textvariable=self.var, font=T.FONT_MONO,
                              width=width, bg=T.BG_INPUT, fg=T.FG,
                              insertbackground=T.FG, relief="flat",
                              highlightthickness=1, highlightbackground=T.BORDER,
                              highlightcolor=T.ACCENT)
        self.entry.pack(side="left", ipady=3)
        self.button = tk.Button(self, text="▾", font=T.FONT, command=self.toggle,
                                bg=T.BG_BUTTON, fg=T.FG_DIM, relief="flat", bd=0,
                                padx=6, pady=2, cursor="hand2",
                                activebackground=T.BORDER)
        self.button.pack(side="left")
        self.entry.bind("<FocusOut>", lambda _e: self._validate())
        self.entry.bind("<Return>", lambda _e: self._validate())

    # ------------------------------------------------------------- batasan
    def set_bounds(self, minimum, maximum) -> None:
        """Batasi ke rentang yang ada di arsip. Terima date atau teks."""
        self.minimum = minimum if isinstance(minimum, date) else parse_date(str(minimum))
        self.maximum = maximum if isinstance(maximum, date) else parse_date(str(maximum))
        self._validate(silent=True)

    def _clamp(self, value: date) -> date:
        if self.minimum and value < self.minimum:
            return self.minimum
        if self.maximum and value > self.maximum:
            return self.maximum
        return value

    def _validate(self, silent: bool = False) -> None:
        current = parse_date(self.var.get())
        if current is None:
            if self.maximum:
                self.var.set(self.maximum.isoformat())
            return
        clamped = self._clamp(current)
        if clamped != current:
            self.var.set(clamped.isoformat())
        elif current.isoformat() != self.var.get().strip():
            self.var.set(current.isoformat())
        if not silent and self.on_change:
            self.on_change()

    def get_date(self) -> date | None:
        return parse_date(self.var.get())

    # -------------------------------------------------------------- popup
    def toggle(self) -> None:
        if self._popup is not None:
            self._close()
            return
        self._open()

    def _open(self) -> None:
        anchor = self.get_date() or self.maximum or date.today()
        anchor = self._clamp(anchor)
        self._popup = _CalendarPopup(self, anchor, self.minimum, self.maximum,
                                     self._pick, self._close)

    def _close(self) -> None:
        if self._popup is not None:
            self._popup.destroy()
            self._popup = None

    def _pick(self, chosen: date) -> None:
        self.var.set(chosen.isoformat())
        self._close()
        if self.on_change:
            self.on_change()


class _CalendarPopup(tk.Toplevel):
    def __init__(self, parent: DateEntry, anchor: date, minimum, maximum,
                 on_pick, on_close):
        super().__init__(parent)
        self.parent = parent
        self.minimum, self.maximum = minimum, maximum
        self.on_pick, self.on_close = on_pick, on_close
        self.shown = anchor.replace(day=1)

        self.overrideredirect(True)
        self.configure(bg=T.BORDER)
        frame = tk.Frame(self, bg=T.BG_CARD)
        frame.pack(padx=1, pady=1)

        header = tk.Frame(frame, bg=T.BG_CARD)
        header.pack(fill="x", padx=6, pady=(6, 2))
        self.prev = tk.Button(header, text="‹", font=T.FONT_BOLD, bd=0, relief="flat",
                              bg=T.BG_CARD, fg=T.ACCENT, cursor="hand2",
                              activebackground=T.BG_ALT,
                              command=lambda: self._shift(-1))
        self.prev.pack(side="left")
        self.title_label = tk.Label(header, bg=T.BG_CARD, fg=T.FG, font=T.FONT_BOLD,
                                    width=17)
        self.title_label.pack(side="left", padx=4)
        self.next = tk.Button(header, text="›", font=T.FONT_BOLD, bd=0, relief="flat",
                              bg=T.BG_CARD, fg=T.ACCENT, cursor="hand2",
                              activebackground=T.BG_ALT,
                              command=lambda: self._shift(1))
        self.next.pack(side="left")

        self.grid_frame = tk.Frame(frame, bg=T.BG_CARD)
        self.grid_frame.pack(padx=6, pady=(0, 4))

        footer = tk.Frame(frame, bg=T.BG_CARD)
        footer.pack(fill="x", padx=6, pady=(0, 6))
        self.range_label = tk.Label(footer, bg=T.BG_CARD, fg=T.FG_MUTED,
                                    font=T.FONT_SMALL)
        self.range_label.pack(side="left")
        tk.Button(footer, text="Terbaru", font=T.FONT_SMALL, bd=0, relief="flat",
                  bg=T.BG_BUTTON, fg=T.FG, cursor="hand2", padx=8,
                  activebackground=T.BORDER,
                  command=self._pick_latest).pack(side="right")

        self._render()
        self._place()
        self.bind("<Escape>", lambda _e: self.on_close())
        self.bind("<FocusOut>", self._maybe_close)
        self.after(10, self.focus_set)

    def _place(self) -> None:
        self.update_idletasks()
        x = self.parent.winfo_rootx()
        y = self.parent.winfo_rooty() + self.parent.winfo_height() + 2
        screen_bottom = self.parent.winfo_screenheight()
        if y + self.winfo_height() > screen_bottom:
            y = self.parent.winfo_rooty() - self.winfo_height() - 2
        self.geometry(f"+{x}+{max(y, 0)}")

    def _maybe_close(self, _event) -> None:
        # Jangan tutup saat fokus berpindah ke tombol di dalam popup sendiri.
        self.after(120, lambda: None if self.focus_displayof() else self.on_close())

    def _shift(self, months: int) -> None:
        year, month = self.shown.year, self.shown.month + months
        year += (month - 1) // 12
        month = (month - 1) % 12 + 1
        self.shown = date(year, month, 1)
        self._render()

    def _pick_latest(self) -> None:
        if self.maximum:
            self.on_pick(self.maximum)

    def _in_range(self, value: date) -> bool:
        if self.minimum and value < self.minimum:
            return False
        if self.maximum and value > self.maximum:
            return False
        return True

    def _render(self) -> None:
        for child in self.grid_frame.winfo_children():
            child.destroy()

        self.title_label.configure(
            text=f"{BULAN[self.shown.month - 1]} {self.shown.year}")

        last_of_prev = self.shown - timedelta(days=1)
        first_of_next = (self.shown.replace(day=28) + timedelta(days=4)).replace(day=1)
        self.prev.configure(
            state="normal" if not self.minimum or last_of_prev >= self.minimum
            else "disabled",
            fg=T.ACCENT if not self.minimum or last_of_prev >= self.minimum else T.FG_MUTED)
        self.next.configure(
            state="normal" if not self.maximum or first_of_next <= self.maximum
            else "disabled",
            fg=T.ACCENT if not self.maximum or first_of_next <= self.maximum else T.FG_MUTED)

        for column, name in enumerate(HARI):
            tk.Label(self.grid_frame, text=name, bg=T.BG_CARD, fg=T.FG_MUTED,
                     font=T.FONT_SMALL, width=4).grid(row=0, column=column, pady=(0, 2))

        selected = self.parent.get_date()
        weeks = calendar.Calendar(firstweekday=0).monthdatescalendar(
            self.shown.year, self.shown.month)
        for row, week in enumerate(weeks, start=1):
            for column, day in enumerate(week):
                other_month = day.month != self.shown.month
                usable = self._in_range(day) and not other_month
                if day == selected and usable:
                    background, foreground = T.ACCENT, T.ON_ACCENT
                elif not usable:
                    background, foreground = T.BG_CARD, T.FG_MUTED
                else:
                    background, foreground = T.BG_ALT, T.FG
                button = tk.Label(self.grid_frame, text=str(day.day), width=4,
                                  bg=background, fg=foreground, font=T.FONT,
                                  padx=2, pady=2)
                button.grid(row=row, column=column, padx=1, pady=1)
                if usable:
                    button.configure(cursor="hand2")
                    button.bind("<Button-1>", lambda _e, d=day: self.on_pick(d))
                    button.bind("<Enter>", lambda e: e.widget.configure(
                        bg=T.BORDER) if e.widget["bg"] != T.ACCENT else None)
                    button.bind("<Leave>", lambda e, b=background: e.widget.configure(
                        bg=b) if e.widget["bg"] != T.ACCENT else None)

        if self.minimum and self.maximum:
            self.range_label.configure(
                text=f"data: {self.minimum:%d %b %Y} – {self.maximum:%d %b %Y}")
        else:
            self.range_label.configure(text="arsip kosong")
