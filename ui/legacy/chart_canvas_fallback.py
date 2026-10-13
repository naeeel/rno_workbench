# [F1] dipindah dari arsip_kpi_pmows/chart_canvas_fallback.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
chart_canvas_fallback.py — chart cadangan tanpa dependensi tambahan
===================================================================

Dipakai HANYA kalau matplotlib tidak terpasang. Digambar di atas tk.Canvas,
yang tidak punya anti-aliasing sama sekali, jadi garis diagonalnya bergerigi.
Fungsional, tapi kualitasnya di bawah versi matplotlib.

Digambar langsung di atas tk.Canvas. Sengaja tidak memakai matplotlib:
paket itu besar dan perlu pemasangan tambahan di tiap komputer, sementara
Tkinter sudah ada bersama Python. Chart di sini tidak perlu selengkap
matplotlib — yang dibutuhkan cuma garis, kolom bertumpuk, sumbu terbaca,
legenda, dan pembacaan nilai saat kursor digerakkan.

Ekspor Excel tetap ada dan tidak berubah; ini menjadikannya opsional, bukan
satu-satunya cara melihat bentuk data.
"""

from __future__ import annotations

import math
from datetime import date, datetime

import tkinter as tk

from ui.legacy import theme as T

BG_CARD = T.BG_CARD
BG_PLOT = T.BG_LIST
FG = T.FG
FG_DIM = T.FG_DIM
GRID = T.GRID
AXIS = T.AXIS
WARN = T.WARN
FONT = T.FONT_SMALL
FONT_BOLD = ("Segoe UI", 8, "bold")
SERIES_COLOURS = T.SERIES_COLOURS

PAD_LEFT, PAD_RIGHT, PAD_TOP, PAD_BOTTOM = 72, 18, 30, 54
LEGEND_HEIGHT = 20


def _nice_step(span: float, target_ticks: int = 5) -> float:
    """Langkah sumbu yang enak dibaca: kelipatan 1, 2, atau 5 dari pangkat 10."""
    if span <= 0:
        return 1.0
    raw = span / max(target_ticks, 1)
    power = 10 ** math.floor(math.log10(raw))
    for multiple in (1, 2, 5, 10):
        if raw <= multiple * power:
            return multiple * power
    return 10 * power


def _format_value(value: float) -> str:
    absolute = abs(value)
    if absolute >= 1_000_000:
        return f"{value / 1_000_000:,.2f}M"
    if absolute >= 10_000:
        return f"{value / 1_000:,.1f}k"
    if absolute >= 100:
        return f"{value:,.0f}"
    if absolute >= 1:
        return f"{value:,.2f}"
    return f"{value:,.4f}".rstrip("0").rstrip(".")


def _format_bucket(value, bucket_kind: str) -> str:
    if bucket_kind == "hour":
        try:
            return f"{int(value):02d}:00"
        except (TypeError, ValueError):
            return str(value)
    if isinstance(value, (datetime, date)):
        return value.strftime("%d %b" if bucket_kind == "date" else "%d/%m %H:%M")
    text = str(value)
    return text[:10] if bucket_kind == "date" else text[:16]


class ChartCanvas(tk.Frame):
    """
    Chart garis atau kolom bertumpuk. Menggambar ulang saat ukurannya berubah,
    jadi ikut melar bersama jendela.
    """

    def __init__(self, master, height: int = 300):
        super().__init__(master, bg=BG_CARD)
        self.canvas = tk.Canvas(self, bg=BG_PLOT, highlightthickness=1,
                                highlightbackground="#3A3A3A", height=height)
        self.canvas.pack(fill="both", expand=True)
        self.readout = tk.Label(self, text="", bg=BG_CARD, fg=FG_DIM, font=FONT,
                                anchor="w", justify="left")
        self.readout.pack(fill="x", pady=(2, 0))

        self._buckets: list = []
        self._series: list[tuple[str, list]] = []
        self._partial: set[int] = set()
        self._title = ""
        self._bucket_kind = "date"
        self._stacked = False
        self._points: list[tuple[float, int]] = []  # (x layar, indeks bucket)

        self.canvas.bind("<Configure>", lambda _e: self._draw())
        self.canvas.bind("<Motion>", self._on_motion)
        self.canvas.bind("<Leave>", lambda _e: self._clear_hover())

    # ------------------------------------------------------------------ data
    def show(self, pivoted, bucket_kind: str, title: str, stacked: bool,
             partial_buckets: set | None = None) -> None:
        """
        pivoted : DataFrame dengan kolom pertama = sumbu waktu, sisanya seri
        partial_buckets : nilai bucket yang berasal dari hari belum penuh
        """
        if pivoted is None or len(pivoted) == 0:
            self._buckets, self._series = [], []
            self._title = title
            self._draw()
            return

        columns = list(pivoted.columns)
        self._buckets = pivoted[columns[0]].tolist()
        self._series = [(str(name), pivoted[name].tolist()) for name in columns[1:]]
        self._bucket_kind = bucket_kind
        self._title = title
        self._stacked = stacked and len(self._series) > 1
        partial_buckets = partial_buckets or set()
        self._partial = {index for index, value in enumerate(self._buckets)
                         if value in partial_buckets}
        self._draw()

    def clear(self, message: str = "") -> None:
        self._buckets, self._series, self._partial = [], [], set()
        self._title = message
        self.readout.configure(text="")
        self._draw()

    # --------------------------------------------------------------- gambar
    def _draw(self) -> None:
        canvas = self.canvas
        canvas.delete("all")
        width = canvas.winfo_width()
        height = canvas.winfo_height()
        if width < 60 or height < 60:
            return

        if not self._buckets or not self._series:
            canvas.create_text(width / 2, height / 2, fill=FG_DIM, font=FONT,
                               text=self._title or "Belum ada hasil — jalankan query dulu.")
            return

        legend_rows = math.ceil(len(self._series) / max(1, (width - 40) // 170))
        bottom = height - PAD_BOTTOM - LEGEND_HEIGHT * legend_rows
        left, right, top = PAD_LEFT, width - PAD_RIGHT, PAD_TOP
        if bottom - top < 40:
            return

        values = self._axis_values()
        low, high = self._axis_range(values)
        scale = (bottom - top) / (high - low) if high > low else 1.0

        def to_y(value: float) -> float:
            return bottom - (value - low) * scale

        # judul
        canvas.create_text(left, 12, anchor="w", fill=FG, font=FONT_BOLD,
                           text=self._title)

        # kisi + label sumbu Y
        step = _nice_step(high - low)
        tick = math.floor(low / step) * step
        while tick <= high + step / 2:
            if low - 1e-9 <= tick <= high + 1e-9:
                y = to_y(tick)
                canvas.create_line(left, y, right, y, fill=GRID)
                canvas.create_text(left - 6, y, anchor="e", fill=FG_DIM, font=FONT,
                                   text=_format_value(tick))
            tick += step
        canvas.create_line(left, top, left, bottom, fill=AXIS)
        canvas.create_line(left, bottom, right, bottom, fill=AXIS)

        count = len(self._buckets)
        span = right - left
        if self._stacked:
            slot = span / count
            bar_width = max(2.0, slot * 0.72)
            self._points = [(left + slot * (index + 0.5), index) for index in range(count)]
        else:
            gap = span / max(count - 1, 1) if count > 1 else 0
            self._points = [(left + gap * index if count > 1 else (left + right) / 2, index)
                            for index in range(count)]
            bar_width = 0

        # tanda hari PARSIAL: garis putus di belakang data
        for index in self._partial:
            x = self._points[index][0]
            canvas.create_line(x, top, x, bottom, fill=WARN, dash=(2, 4))

        if self._stacked:
            self._draw_stacked(to_y, bottom, bar_width)
        else:
            self._draw_lines(to_y)

        self._draw_x_labels(bottom, count)
        self._draw_legend(left, bottom + 34, right)

        if self._partial:
            canvas.create_text(right, 12, anchor="e", fill=WARN, font=FONT,
                               text=f"garis putus = {len(self._partial)} hari belum penuh 24 jam")

    def _axis_values(self) -> list[float]:
        if self._stacked:
            totals = []
            for index in range(len(self._buckets)):
                total = sum(self._safe(values[index]) for _, values in self._series)
                totals.append(total)
            return totals + [0.0]
        return [self._safe(value) for _, values in self._series for value in values]

    @staticmethod
    def _safe(value) -> float:
        try:
            number = float(value)
        except (TypeError, ValueError):
            return 0.0
        return 0.0 if number != number else number

    @staticmethod
    def _axis_range(values: list[float]) -> tuple[float, float]:
        clean = [v for v in values if v == v]
        if not clean:
            return 0.0, 1.0
        low, high = min(clean), max(clean)
        if low == high:
            pad = abs(low) * 0.1 or 1.0
            return low - pad, high + pad
        margin = (high - low) * 0.08
        # Nol disertakan supaya tinggi batang mewakili besaran sebenarnya.
        return (min(low - margin, 0.0) if low > 0 else low - margin), high + margin

    def _draw_lines(self, to_y) -> None:
        canvas = self.canvas
        for order, (name, values) in enumerate(self._series):
            colour = SERIES_COLOURS[order % len(SERIES_COLOURS)]
            path: list[float] = []
            for (x, index) in self._points:
                raw = values[index]
                try:
                    number = float(raw)
                except (TypeError, ValueError):
                    number = float("nan")
                if number != number:  # NaN memutus garis, bukan digambar sebagai 0
                    if len(path) >= 4:
                        canvas.create_line(*path, fill=colour, width=2, smooth=False)
                    path = []
                    continue
                path.extend([x, to_y(number)])
            if len(path) >= 4:
                canvas.create_line(*path, fill=colour, width=2, smooth=False)
            if len(self._buckets) <= 60:
                for position in range(0, len(path), 2):
                    x, y = path[position], path[position + 1]
                    canvas.create_oval(x - 2.5, y - 2.5, x + 2.5, y + 2.5,
                                       fill=colour, outline=BG_PLOT, width=1)

    def _draw_stacked(self, to_y, bottom: float, bar_width: float) -> None:
        canvas = self.canvas
        for (x, index) in self._points:
            running = 0.0
            for order, (name, values) in enumerate(self._series):
                value = self._safe(values[index])
                if value == 0:
                    continue
                colour = SERIES_COLOURS[order % len(SERIES_COLOURS)]
                y_low, y_high = to_y(running), to_y(running + value)
                canvas.create_rectangle(x - bar_width / 2, y_high,
                                        x + bar_width / 2, y_low,
                                        fill=colour, outline="")
                running += value

    def _draw_x_labels(self, bottom: float, count: int) -> None:
        canvas = self.canvas
        # Label ditipiskan supaya tidak saling tumpuk.
        every = max(1, math.ceil(count / 14))
        for (x, index) in self._points:
            if index % every and index != count - 1:
                continue
            canvas.create_line(x, bottom, x, bottom + 4, fill=AXIS)
            canvas.create_text(x, bottom + 8, anchor="n", fill=FG_DIM, font=FONT,
                               text=_format_bucket(self._buckets[index], self._bucket_kind))

    def _draw_legend(self, left: float, y: float, right: float) -> None:
        canvas = self.canvas
        x = left
        for order, (name, _values) in enumerate(self._series):
            colour = SERIES_COLOURS[order % len(SERIES_COLOURS)]
            if x + 170 > right and x > left:
                x = left
                y += LEGEND_HEIGHT
            canvas.create_rectangle(x, y - 4, x + 10, y + 4, fill=colour, outline="")
            label = name if len(name) <= 22 else name[:21] + "…"
            canvas.create_text(x + 15, y, anchor="w", fill=FG_DIM, font=FONT, text=label)
            x += 170

    # ---------------------------------------------------------------- hover
    def _on_motion(self, event) -> None:
        if not self._points:
            return
        nearest = min(self._points, key=lambda item: abs(item[0] - event.x))
        if abs(nearest[0] - event.x) > 40:
            self._clear_hover()
            return
        index = nearest[1]
        self.canvas.delete("hover")
        self.canvas.create_line(nearest[0], PAD_TOP, nearest[0],
                                self.canvas.winfo_height() - PAD_BOTTOM,
                                fill=T.BORDER_STRONG, tags="hover")
        parts = []
        for name, values in self._series:
            raw = values[index]
            try:
                number = float(raw)
                text = "-" if number != number else _format_value(number)
            except (TypeError, ValueError):
                text = "-"
            parts.append(f"{name}={text}")
        mark = "  [PARSIAL]" if index in self._partial else ""
        head = _format_bucket(self._buckets[index], self._bucket_kind)
        self.readout.configure(text=f"{head}{mark}   " + "   ".join(parts[:8]),
                               fg=WARN if mark else FG_DIM)

    def _clear_hover(self) -> None:
        self.canvas.delete("hover")
        self.readout.configure(text="", fg=FG_DIM)
