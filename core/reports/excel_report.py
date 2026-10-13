# [F1] dipindah dari arsip_kpi_pmows/excel_report.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
excel_report.py — Lapis 3: workbook Excel berisi chart
=======================================================

Menerima hasil query dari pmows_query dan menulis satu workbook:

    Ringkasan   cakupan, aturan agregasi, dan pemeriksaan integritas
    D_<metrik>  data terpivot: baris = sumbu waktu, kolom = seri
    Chart       satu chart per metrik, ditumpuk vertikal

Chart dibangun langsung dengan openpyxl, bukan lewat ekstensi excel DuckDB.
Alasannya: ekstensi itu perlu `INSTALL excel` yang butuh akses internet
sekali di komputer yang memakainya, sementara openpyxl sudah menjadi
kebutuhan pipeline ini dan bekerja sepenuhnya luring.

Aturan yang ikut tertulis di sheet Ringkasan (bukan disembunyikan di kode):
  * rasio  = SUM(Num) / SUM(Den)  — bukan rata-rata persentase per cell
  * skalar = SUM atau AVG sesuai pilihan
  * hari yang belum penuh 24 jam ditandai PARSIAL dan TIDAK dipakai
    sebagai pembanding tren
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core import theme as T

_S = T.excel_styles()
FONT_NAME = T.XL_FONT
HEAD_FILL = _S["head_fill"]
HEAD_FONT = _S["head_font"]
BODY_FONT = _S["body"]
TITLE_FONT = _S["title"]
SUB_FONT = _S["sub"]
NOTE_FONT = _S["note"]
GOOD_FILL = _S["good"]
WARN_FILL = _S["warn"]
BAD_FILL = _S["bad"]
INFO_FILL = _S["neutral"]
CAT_FILL = _S["band"]

# Metrik yang lebih terbaca sebagai kolom bertumpuk daripada garis: volume
# yang berpindah antar band/site (kasus band 2300 yang padam) hanya terlihat
# kalau komposisinya ditumpuk.
STACKED_HINT = ("payload", "traffic", "volume", "user")

BUCKET_TITLE = {"date": "Tanggal", "time": "Waktu", "hour": "Jam"}


def _is_stacked(metric: str, series_count: int) -> bool:
    return series_count > 1 and any(key in metric.lower() for key in STACKED_HINT)


def pivot_result(frame: pd.DataFrame, group_by: list[str]) -> pd.DataFrame:
    """
    Ubah hasil query jadi bentuk yang bisa dibaca chart: satu kolom sumbu
    waktu, lalu satu kolom per seri.
    """
    if frame.empty:
        return frame
    if not group_by:
        pivoted = frame[["bucket", "value"]].copy()
        pivoted.columns = ["bucket", "nilai"]
        return pivoted

    present = [column for column in group_by if column in frame.columns]
    if not present:
        pivoted = frame[["bucket", "value"]].copy()
        pivoted.columns = ["bucket", "nilai"]
        return pivoted

    # Nilai kosong pada kolom pengelompokan diberi label, bukan dibuang.
    # pivot_table membuang baris ber-NaN di kolom `columns`, jadi kalau
    # site_id belum terisi (siteref tidak terpasang saat ingest) SELURUH
    # baris hilang — tabel tetap tampak berisi sementara chart kosong.
    working = frame.copy()
    for column in present:
        working[column] = (working[column].astype("object")
                           .where(working[column].notna(), f"(tanpa {column})"))
        working[column] = working[column].astype(str)

    wide = working.pivot_table(index="bucket", columns=present, values="value",
                               aggfunc="first", dropna=False)
    wide.columns = [" / ".join(str(part) for part in column)
                    if isinstance(column, tuple) else str(column)
                    for column in wide.columns]
    wide = wide.dropna(axis=1, how="all")
    return wide.reset_index()


def _write_sheet(book: Workbook, title: str, frame: pd.DataFrame) -> tuple:
    sheet = book.create_sheet(title[:31])
    for index, name in enumerate(frame.columns, start=1):
        cell = sheet.cell(1, index, str(name))
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for row_index, (_, row) in enumerate(frame.iterrows(), start=2):
        for column_index, value in enumerate(row.tolist(), start=1):
            if isinstance(value, float) and value != value:  # NaN
                value = None
            elif isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()
            cell = sheet.cell(row_index, column_index, value)
            cell.font = BODY_FONT
            if column_index > 1 and isinstance(value, (int, float)):
                cell.number_format = "#,##0.00##"
    sheet.column_dimensions["A"].width = 20
    for index in range(2, len(frame.columns) + 1):
        sheet.column_dimensions[get_column_letter(index)].width = 16
    sheet.freeze_panes = "B2"
    return sheet, len(frame) + 1, len(frame.columns)


def _make_chart(metric: str, bucket: str, sheet, rows: int, columns: int):
    series_count = columns - 1
    if _is_stacked(metric, series_count):
        chart = BarChart()
        chart.type = "col"
        chart.grouping = "stacked"
        chart.overlap = 100
    else:
        chart = LineChart()
        chart.smooth = False

    chart.title = metric
    chart.y_axis.title = metric
    chart.x_axis.title = BUCKET_TITLE.get(bucket, "Waktu")
    chart.height, chart.width = 8.5, 30
    chart.style = 2

    data = Reference(sheet, min_col=2, max_col=columns, min_row=1, max_row=rows)
    categories = Reference(sheet, min_col=1, min_row=2, max_row=rows)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    # Tanpa dua baris ini, sumbu bisa hilang sama sekali di Excel.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    return chart


def _write_summary(book: Workbook, meta: dict, blocks: list[dict]) -> None:
    sheet = book.create_sheet("Ringkasan", 0)
    sheet["A1"] = meta.get("title", "Laporan KPI")
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = f"Dibuat {datetime.now():%Y-%m-%d %H:%M}"
    sheet["A2"].font = NOTE_FONT

    row = 4
    sheet.cell(row, 1, "Cakupan").font = Font(name=FONT_NAME, bold=True, size=11)
    row += 1
    for key, value in (("Teknologi", meta.get("tech")),
                       ("Sumber (grain)", meta.get("grain")),
                       ("Tampilan", meta.get("view")),
                       ("Rentang", f"{meta.get('start')} … {meta.get('end')}"),
                       ("Filter site_id", meta.get("site") or "(semua)"),
                       ("Filter band", meta.get("band") or "(semua)"),
                       ("Dikelompokkan per", " + ".join(meta.get("by") or []) or "(tidak)"),
                       ("Agregasi skalar", meta.get("agg"))):
        sheet.cell(row, 1, key).font = BODY_FONT
        sheet.cell(row, 2, str(value)).font = BODY_FONT
        row += 1

    row += 1
    sheet.cell(row, 1, "Metrik dalam laporan ini").font = Font(
        name=FONT_NAME, bold=True, size=11)
    row += 1
    for index, header in enumerate(["Metrik", "Jenis", "Baris", "Seri", "Sheet data",
                                    "Hari PARSIAL"], start=1):
        cell = sheet.cell(row, index, header)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    row += 1
    for block in blocks:
        sheet.cell(row, 1, block["metric"]).font = BODY_FONT
        sheet.cell(row, 2, block["kind"]).font = BODY_FONT
        sheet.cell(row, 3, block["rows"]).font = BODY_FONT
        sheet.cell(row, 4, block["series"]).font = BODY_FONT
        sheet.cell(row, 5, block["sheet"]).font = BODY_FONT
        cell = sheet.cell(row, 6, block["partial"])
        cell.font = BODY_FONT
        if block["partial"]:
            for column in range(1, 7):
                sheet.cell(row, column).fill = WARN_FILL
        row += 1

    row += 2
    sheet.cell(row, 1, "Cara angka ini dihitung").font = Font(
        name=FONT_NAME, bold=True, size=11)
    row += 1
    for line in (
        "Rasio dihitung SUM(Num) / SUM(Den) pada tiap titik waktu — BUKAN rata-rata "
        "persentase per cell.",
        "Rata-rata persentase per cell memberi bobot sama pada cell bertrafik besar "
        "dan kecil, sehingga salah begitu digabung ke level site atau cluster.",
        f"Metrik tanpa pasangan Num/Den diagregasi dengan {meta.get('agg')}.",
        "Hari yang belum penuh 24 jam ditandai PARSIAL di kolom di atas. Hari seperti "
        "itu selalu terlihat seperti penurunan — jangan dipakai sebagai pembanding tren.",
        "Kolom source di data mentah menunjukkan asal tiap baris: daily_auto (tarikan "
        "rutin), manual (file yang di-drop), atau ssv (tambalan dari workbook SSV).",
    ):
        cell = sheet.cell(row, 1, line)
        cell.font = NOTE_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        sheet.row_dimensions[row].height = 26
        row += 1

    sheet.column_dimensions["A"].width = 46
    for index in range(2, 9):
        sheet.column_dimensions[get_column_letter(index)].width = 15


def build_report(results: dict[str, pd.DataFrame], path: Path, meta: dict) -> Path:
    """
    results : {nama metrik -> DataFrame hasil pmows_query.run_metric}
    meta    : cakupan query (tech, grain, view, rentang, filter, by, agg)
    """
    book = Workbook()
    book.remove(book["Sheet"])
    chart_sheet = book.create_sheet("Chart")
    bucket = meta.get("bucket", "date")
    group_by = meta.get("by") or []

    blocks: list[dict] = []
    anchor_row = 2

    for index, (metric, frame) in enumerate(results.items(), start=1):
        if frame is None or frame.empty:
            blocks.append({"metric": metric, "kind": "-", "rows": 0, "series": 0,
                           "sheet": "(kosong)", "partial": 0})
            continue

        partial = int((frame["status"].astype(str).str.strip() != "").sum()) \
            if "status" in frame.columns else 0
        kind = "rasio" if ("den" in frame.columns and frame["den"].notna().any()) \
            else "skalar"

        pivoted = pivot_result(frame, group_by)
        sheet_name = f"D{index}_{metric}"[:31]
        sheet, rows, columns = _write_sheet(book, sheet_name, pivoted)

        chart = _make_chart(metric, bucket, sheet, rows, columns)
        chart_sheet.add_chart(chart, f"B{anchor_row}")
        anchor_row += 18

        blocks.append({"metric": metric, "kind": kind, "rows": len(pivoted),
                       "series": columns - 1, "sheet": sheet.title, "partial": partial})

    chart_sheet["A1"] = meta.get("title", "Laporan KPI")
    chart_sheet["A1"].font = TITLE_FONT
    chart_sheet.column_dimensions["A"].width = 3

    _write_summary(book, meta, blocks)
    book.active = 0

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)
    return path


if __name__ == "__main__":  # uji cepat mandiri
    import numpy as np

    days = pd.date_range("2026-02-01", periods=10)
    sample = pd.DataFrame({
        "bucket": list(days) * 2,
        "band": ["1800"] * 10 + ["900"] * 10,
        "value": np.r_[np.linspace(400, 520, 10), np.linspace(180, 90, 10)],
        "num": np.nan, "den": np.nan,
        "cells": 12, "observations": 288,
        "status": [""] * 19 + ["PARSIAL"], "source": "daily_auto",
    })
    out = build_report(
        {"4G_Total Payload GB": sample},
        Path("contoh_laporan.xlsx"),
        {"title": "Contoh", "tech": "4G_XL", "grain": "1H", "view": "Per tanggal",
         "start": "2026-02-01", "end": "2026-02-10", "site": None, "band": None,
         "by": ["band"], "agg": "sum", "bucket": "date"},
    )
    print(f"-> {out}")
