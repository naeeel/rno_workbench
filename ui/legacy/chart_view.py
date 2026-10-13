# [F1] dipindah dari arsip_kpi_pmows/chart_view.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
chart_view.py — chart di dalam GUI
===================================

Memakai matplotlib yang ditanam ke Tkinter. Alasannya konkret: tk.Canvas
TIDAK punya anti-aliasing sama sekali — itu bukan sesuatu yang bisa disetel,
melainkan batas Tk itu sendiri, dan itulah kenapa versi sebelumnya terlihat
bergerigi. matplotlib menggambar lewat Agg yang anti-aliased, mengikuti DPI
layar, dan sudah membawa zoom, geser, serta simpan-sebagai-gambar.

Kalau matplotlib tidak terpasang, otomatis jatuh ke `chart_canvas_fallback`
yang berbasis tk.Canvas — tetap bisa dipakai, kualitasnya saja yang lebih
rendah. Jadi matplotlib bersifat menganjurkan, bukan mewajibkan.
"""

from __future__ import annotations

from datetime import date, datetime

import tkinter as tk

from ui.legacy import theme as T

try:
    import matplotlib

    matplotlib.use("TkAgg")
    from matplotlib.backends.backend_tkagg import (FigureCanvasTkAgg,
                                                   NavigationToolbar2Tk)
    from matplotlib.figure import Figure
    from matplotlib.ticker import FuncFormatter, MaxNLocator

    HAS_MATPLOTLIB = True
except Exception:  # pragma: no cover - tergantung lingkungan
    HAS_MATPLOTLIB = False

# Metrik volume dengan beberapa seri lebih terbaca sebagai area bertumpuk.
STACKED_KEYS = ("payload", "traffic", "volume", "user")

BUCKET_TITLE = {"date": "Tanggal", "time": "Waktu", "hour": "Jam"}


def _format_value(value: float, _pos=None) -> str:
    absolute = abs(value)
    if absolute >= 1_000_000:
        return f"{value / 1_000_000:,.1f}M"
    if absolute >= 10_000:
        return f"{value / 1_000:,.0f}k"
    if absolute >= 100:
        return f"{value:,.0f}"
    if absolute >= 1:
        return f"{value:,.2f}"
    return f"{value:,.4f}".rstrip("0").rstrip(".")


def _format_bucket(value, bucket_kind: str) -> str:
    if bucket_kind == "hour":
        try:
            return f"{int(value):02d}"
        except (TypeError, ValueError):
            return str(value)
    if isinstance(value, (datetime, date)):
        return value.strftime("%d %b" if bucket_kind == "date" else "%d/%m %H:%M")
    text = str(value)
    return text[:10] if bucket_kind == "date" else text[5:16]


class ChartCanvas(tk.Frame):
    """
    Antarmuka sama dengan versi tk.Canvas: `show(...)` dan `clear(...)`,
    jadi GUI tidak perlu tahu backend mana yang sedang dipakai.
    """

    def __init__(self, master, height: int = 300):
        super().__init__(master, bg=T.BG_CARD)
        self._fallback = None
        if not HAS_MATPLOTLIB:
            from ui.legacy.chart_canvas_fallback import ChartCanvas as Fallback

            self._fallback = Fallback(self, height=height)
            self._fallback.pack(fill="both", expand=True)
            tk.Label(self, bg=T.BG_CARD, fg=T.WARN, font=T.FONT_SMALL, anchor="w",
                     text=("matplotlib tidak terpasang — memakai penggambar cadangan "
                           "(garis bergerigi, tanpa zoom). Pasang dengan: "
                           "pip install matplotlib")).pack(fill="x")
            return

        self.figure = Figure(figsize=(8, 3.2), dpi=110, facecolor=T.BG_CARD,
                             layout="constrained")
        self.axes = self.figure.add_subplot(111)
        self.canvas = FigureCanvasTkAgg(self.figure, master=self)

        bar = tk.Frame(self, bg=T.BG_CARD)
        bar.pack(fill="x", side="bottom")
        # pack_toolbar=False supaya penempatannya bisa diatur sendiri.
        self.toolbar = NavigationToolbar2Tk(self.canvas, bar, pack_toolbar=False)
        self.toolbar.config(background=T.BG_CARD, bd=0)
        for child in self.toolbar.winfo_children():
            try:
                child.config(background=T.BG_CARD)
            except tk.TclError:
                pass
        self.toolbar.update()
        self.toolbar.pack(side="left")
        self.readout = tk.Label(bar, text="", bg=T.BG_CARD, fg=T.FG_DIM,
                                font=T.FONT_SMALL, anchor="e")
        self.readout.pack(side="right", fill="x", expand=True)

        widget = self.canvas.get_tk_widget()
        widget.configure(height=height, bg=T.BG_CARD, highlightthickness=0)
        widget.pack(fill="both", expand=True)

        self._buckets: list = []
        self._series: list[tuple[str, list]] = []
        self._partial: set[int] = set()
        self._hidden = 0
        self._bucket_kind = "date"
        self.canvas.mpl_connect("motion_notify_event", self._on_motion)
        self._blank("Belum ada hasil — jalankan query dulu.")

    # ------------------------------------------------------------------ API
    def show(self, pivoted, bucket_kind: str, title: str, stacked: bool,
             partial_buckets: set | None = None, max_series: int | None = 12) -> None:
        if self._fallback is not None:
            self._fallback.show(pivoted, bucket_kind, title, stacked, partial_buckets)
            return
        if pivoted is None or len(pivoted) == 0:
            self._blank(title or "Tidak ada baris untuk ditampilkan.")
            return

        columns = list(pivoted.columns)
        buckets = pivoted[columns[0]].tolist()
        series = [(str(name), pivoted[name].tolist()) for name in columns[1:]]
        partial_buckets = partial_buckets or set()

        # Group by entity bisa menghasilkan ratusan seri. Menggambar semuanya
        # membuat grafik jadi kabel kusut dan legendanya menutupi grafiknya
        # sendiri. Yang ditampilkan dibatasi ke seri terbesar, dan jumlah yang
        # disembunyikan disebutkan — bukan dibuang diam-diam.
        hidden = 0
        if max_series and len(series) > max_series:
            def rank(item):
                numbers = [v for v in map(self._as_number, item[1]) if v == v]
                return sum(numbers) / len(numbers) if numbers else float("-inf")

            series = sorted(series, key=rank, reverse=True)
            hidden = len(series) - max_series
            series = series[:max_series]

        self._buckets, self._series = buckets, series
        self._bucket_kind = bucket_kind
        self._hidden = hidden
        self._partial = {index for index, value in enumerate(buckets)
                         if value in partial_buckets}
        self._draw(title, stacked and len(series) > 1)

    @staticmethod
    def _as_number(value) -> float:
        try:
            return float(value)
        except (TypeError, ValueError):
            return float("nan")

    def clear(self, message: str = "") -> None:
        if self._fallback is not None:
            self._fallback.clear(message)
            return
        self._buckets, self._series, self._partial = [], [], set()
        self._hidden = 0
        self._blank(message or "Belum ada hasil — jalankan query dulu.")

    # -------------------------------------------------------------- gambar
    def _blank(self, message: str) -> None:
        self.axes.clear()
        self.axes.set_facecolor(T.BG_CARD)
        for spine in self.axes.spines.values():
            spine.set_visible(False)
        self.axes.set_xticks([])
        self.axes.set_yticks([])
        self.axes.text(0.5, 0.5, message, ha="center", va="center",
                       color=T.FG_MUTED, fontsize=9, transform=self.axes.transAxes)
        self.canvas.draw_idle()
        self.readout.configure(text="")

    def _draw(self, title: str, stacked: bool) -> None:
        axes = self.axes
        axes.clear()
        axes.set_facecolor(T.BG_CARD)

        positions = list(range(len(self._buckets)))
        labels = [_format_bucket(value, self._bucket_kind) for value in self._buckets]

        def clean(values):
            result = []
            for value in values:
                try:
                    number = float(value)
                except (TypeError, ValueError):
                    number = float("nan")
                result.append(number)
            return result

        if stacked:
            # Area bertumpuk perlu nilai numerik penuh; NaN dianggap nol di sini
            # karena tumpukan tidak bisa "berlubang" di tengah.
            bottom = [0.0] * len(positions)
            for order, (name, values) in enumerate(self._series):
                numbers = [0.0 if v != v else v for v in clean(values)]
                axes.bar(positions, numbers, bottom=bottom, width=0.78,
                         label=name, color=T.SERIES_COLOURS[order % len(T.SERIES_COLOURS)],
                         edgecolor="none")
                bottom = [b + n for b, n in zip(bottom, numbers)]
        else:
            for order, (name, values) in enumerate(self._series):
                # NaN memutus garis, bukan digambar sebagai nol — "tidak ada
                # data" tidak boleh terbaca seperti "trafiknya nol".
                axes.plot(positions, clean(values), label=name, linewidth=1.8,
                          marker="o" if len(positions) <= 60 else None,
                          markersize=3.5,
                          color=T.SERIES_COLOURS[order % len(T.SERIES_COLOURS)])

        for index in self._partial:
            axes.axvline(index, color=T.WARN, linestyle="--", linewidth=1,
                         alpha=0.7, zorder=0)

        heading = title
        if self._hidden:
            heading += (f"   ({len(self._series)} seri terbesar ditampilkan, "
                        f"{self._hidden} lainnya disembunyikan)")
        axes.set_title(heading, fontsize=10, fontweight="bold", color=T.FG, loc="left")
        axes.set_xlabel(BUCKET_TITLE.get(self._bucket_kind, "Waktu"),
                        fontsize=8, color=T.FG_DIM)
        axes.grid(True, axis="y", color=T.GRID, linewidth=0.8)
        axes.set_axisbelow(True)
        for side in ("top", "right"):
            axes.spines[side].set_visible(False)
        for side in ("left", "bottom"):
            axes.spines[side].set_color(T.BORDER)

        # Makin banyak seri, makin sempit ruang tersisa untuk label tanggal.
        target_ticks = 14 if len(self._series) <= 12 else 9
        step = max(1, len(positions) // target_ticks)
        axes.set_xticks(positions[::step])
        axes.set_xticklabels(labels[::step], fontsize=8, color=T.FG_DIM,
                             rotation=0 if self._bucket_kind == "hour" else 30,
                             ha="center" if self._bucket_kind == "hour" else "right")
        axes.yaxis.set_major_formatter(FuncFormatter(_format_value))
        axes.yaxis.set_major_locator(MaxNLocator(nbins=6))
        axes.tick_params(axis="y", labelsize=8, colors=T.FG_DIM, length=0)
        axes.tick_params(axis="x", colors=T.FG_DIM, length=3)

        if 1 < len(self._series) <= 24:
            # Legenda dijaga maksimal 3 baris; lebih dari itu ia memakan
            # ruang grafiknya sendiri.
            columns = max(1, min(6, -(-len(self._series) // 3)))
            axes.legend(fontsize=7.5, frameon=False, ncol=columns,
                        loc="upper left", bbox_to_anchor=(0, -0.22),
                        labelcolor=T.FG_DIM, handlelength=1.4,
                        columnspacing=1.0, borderaxespad=0)
        elif len(self._series) > 24:
            axes.text(0, -0.22, f"{len(self._series)} seri — legenda "
                                f"disembunyikan; arahkan kursor untuk membaca nilai",
                      transform=axes.transAxes, fontsize=7.5, color=T.FG_MUTED,
                      va="top")

        if self._partial:
            axes.text(1.0, 1.02, f"garis putus = {len(self._partial)} hari belum penuh",
                      transform=axes.transAxes, ha="right", fontsize=7.5, color=T.WARN)

        self.canvas.draw_idle()
        self.readout.configure(text="seret untuk geser · kaca pembesar untuk zoom · "
                                    "rumah untuk kembali")

    # ---------------------------------------------------------------- hover
    def _on_motion(self, event) -> None:
        if not self._series or event.inaxes is not self.axes or event.xdata is None:
            return
        index = int(round(event.xdata))
        if index < 0 or index >= len(self._buckets):
            return
        # Dengan puluhan seri, menampilkan semuanya membuat baris pembacaan
        # tak terbaca. Ambil yang nilainya terbesar di titik itu.
        scored = []
        for name, values in self._series:
            number = self._as_number(values[index])
            scored.append((number if number == number else float("-inf"), name, number))
        scored.sort(reverse=True)
        parts = [f"{name}={'-' if number != number else _format_value(number)}"
                 for _score, name, number in scored[:6]]
        if len(self._series) > 6:
            parts.append(f"(+{len(self._series) - 6} seri lain)")
        mark = "  [PARSIAL]" if index in self._partial else ""
        head = _format_bucket(self._buckets[index], self._bucket_kind)
        self.readout.configure(text=f"{head}{mark}   " + "   ".join(parts),
                               fg=T.WARN if mark else T.FG_DIM)
