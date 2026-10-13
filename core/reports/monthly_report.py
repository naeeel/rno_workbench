# [F1] dipindah dari arsip_kpi_pmows/monthly_report.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
monthly_report.py — B7: laporan bulanan pengganti Dashboard_<Bulan>.xlsx
=========================================================================

Menggantikan cara lama membuat dashboard bulanan: "salin file bulan lalu,
timpa sheet RAW". Cara itu yang melahirkan hampir semua cacat di edisi
Februari — kolom tanggal masih berisi bulan sebelumnya, sheet turunan
berhenti sebelum baris terakhir, rumus tergeser tiga baris, dan label kolom
tidak lagi cocok dengan kolom yang ditariknya.

Di sini workbook dibangun dari nol setiap bulan, langsung dari arsip. Tidak
ada yang diwarisi dari bulan lalu, jadi tidak ada yang bisa tertinggal.

Isi workbook:
    Ringkasan    cakupan, aturan hitung, dan hasil pemeriksaan integritas
    Integritas   temuan per cell: tidak melapor, berhenti melapor, mulai
                 melapor, atau tidak ada di siteref
    Per Site     satu baris per site, tiap KPI satu kolom
    Per Band     satu baris per band
    Harian       deret harian per KPI (sumber chart)
    Chart        satu chart per KPI

Pemakaian:
    python monthly_report.py --archive ./archive --tech 4G_XL \\
           --start 2026-01-20 --end 2026-02-20 --title "CCH Februari 2026" \\
           --out Dashboard_CCH_Februari.xlsx
"""

from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

import duckdb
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

# KPI yang masuk laporan bulanan, berikut cara agregasinya.
# 'rasio'   -> SUM(num)/SUM(den), dikali faktor
# 'jumlah'  -> SUM(value)
DEFAULT_KPIS: list[tuple[str, str, float]] = [
    ("4G_Total Payload GB", "jumlah", 1.0),
    ("4G_VoLTE Traffic (Erl)", "jumlah", 1.0),
    ("4G_Connected User", "jumlah", 1.0),
    ("4G_DL Resource Block Utilizing Rate", "rasio", 100.0),
    ("4G_Cell_CQI", "rasio", 1.0),
    ("4G_Downlink User Throughput", "rasio", 1.0),
    ("4G_Cell_Handover Success Rate Inter and Intra_Frequency", "rasio", 100.0),
    ("4G_Cell_QPSK Rate", "rasio", 100.0),
    ("4G_Cell_Last TTI Ratio", "rasio", 100.0),
    ("4G_Average TA", "rasio", 1.0),
]

STACKED_KEYS = ("payload", "traffic", "user")


def available_columns(connection) -> set[str]:
    """Kolom yang benar-benar ada di arsip."""
    return {row[1] for row in connection.execute("DESCRIBE obs").fetchall()}


def optional(connection, column: str, alias: str | None = None) -> str:
    """
    Rujuk kolom yang mungkin belum ada di arsip lama.

    Arsip yang ditulis sebelum kolom `site_source` dan `msc` ditambahkan
    tidak memuat keduanya, dan DuckDB menolak seluruh query kalau kolomnya
    disebut. Laporan tetap harus bisa dibuat dari arsip lama, jadi kolom
    yang hilang diganti NULL.
    """
    alias = alias or column
    if column in available_columns(connection):
        return f"ANY_VALUE({column}) AS {alias}"
    return f"CAST(NULL AS VARCHAR) AS {alias}"


def connect(archive: Path) -> duckdb.DuckDBPyConnection:
    connection = duckdb.connect()
    connection.execute(
        f"""
        CREATE VIEW obs AS
        SELECT * FROM read_parquet('{archive.as_posix()}/**/*.parquet',
                                   hive_partitioning = 1, union_by_name = true)
        """
    )
    return connection


def available_kpis(connection, tech: str, grain: str, start, end) -> list:
    present = connection.execute("""
        SELECT DISTINCT base_metric FROM obs
        WHERE tech = ? AND grain = ?
          AND (? IS NULL OR date >= CAST(? AS DATE))
          AND (? IS NULL OR date <= CAST(? AS DATE))
          AND value IS NOT NULL
    """, [tech, grain, start, start, end, end]).df()["base_metric"].tolist()
    return [item for item in DEFAULT_KPIS if item[0] in set(present)]


def aggregate(connection, tech: str, grain: str, start, end, kpis: list,
              dimension: str | None) -> pd.DataFrame:
    """
    Satu baris per nilai dimensi (atau satu baris total), satu kolom per KPI.
    Rasio dihitung SUM(num)/SUM(den) — bukan rata-rata rasio per cell, yang
    pada data CCH Februari menggeser DL User Throughput sampai +102%.
    """
    frames = []
    for metric, kind, factor in kpis:
        group = f"{dimension}," if dimension else ""
        select = f"CAST({dimension} AS VARCHAR) AS dim," if dimension else "'TOTAL' AS dim,"
        if kind == "rasio":
            value = ("SUM(CASE WHEN role = 'NUM' THEN value END) / "
                     "NULLIF(SUM(CASE WHEN role = 'DEN' THEN value END), 0)")
        else:
            value = "SUM(CASE WHEN role NOT IN ('NUM','DEN') THEN value END)"
        frame = connection.execute(f"""
            SELECT {select} {value} * {factor} AS val
            FROM obs
            WHERE tech = ? AND grain = ? AND base_metric = ?
              AND (? IS NULL OR date >= CAST(? AS DATE))
              AND (? IS NULL OR date <= CAST(? AS DATE))
            GROUP BY {group} 1
        """, [tech, grain, metric, start, start, end, end]).df()
        frame = frame.rename(columns={"val": metric})
        frames.append(frame.set_index("dim"))
    if not frames:
        return pd.DataFrame()
    merged = pd.concat(frames, axis=1).reset_index()
    return merged.sort_values("dim")


def daily_series(connection, tech: str, grain: str, start, end,
                 kpis: list) -> pd.DataFrame:
    frames = []
    for metric, kind, factor in kpis:
        if kind == "rasio":
            value = ("SUM(CASE WHEN role = 'NUM' THEN value END) / "
                     "NULLIF(SUM(CASE WHEN role = 'DEN' THEN value END), 0)")
        else:
            value = "SUM(CASE WHEN role NOT IN ('NUM','DEN') THEN value END)"
        frame = connection.execute(f"""
            SELECT date, {value} * {factor} AS val
            FROM obs
            WHERE tech = ? AND grain = ? AND base_metric = ?
              AND (? IS NULL OR date >= CAST(? AS DATE))
              AND (? IS NULL OR date <= CAST(? AS DATE))
            GROUP BY date ORDER BY date
        """, [tech, grain, metric, start, start, end, end]).df()
        frames.append(frame.rename(columns={"val": metric}).set_index("date"))
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, axis=1).reset_index()


def integrity(connection, tech: str, grain: str, start, end) -> dict:
    """
    Pemeriksaan yang tidak ada di workbook lama. Tiap temuan menyebut cell
    dan tanggalnya, bukan sekadar jumlah — supaya bisa langsung ditindaklanjuti.
    """
    bounds = [tech, grain, start, start, end, end]
    per_cell = connection.execute(f"""
        SELECT entity,
               ANY_VALUE(site_id)                 AS site_id,
               {optional(connection, "site_source")},
               ANY_VALUE(cluster)                 AS cluster,
               ANY_VALUE(CAST(band AS VARCHAR))   AS band,
               ANY_VALUE(vendor)                  AS vendor,
               COUNT(DISTINCT date)               AS hari_terdata,
               COUNT(DISTINCT CASE WHEN value IS NOT NULL THEN date END) AS hari_bernilai,
               MIN(CASE WHEN value IS NOT NULL THEN date END)::VARCHAR   AS pertama,
               MAX(CASE WHEN value IS NOT NULL THEN date END)::VARCHAR   AS terakhir
        FROM obs
        WHERE tech = ? AND grain = ?
          AND (? IS NULL OR date >= CAST(? AS DATE))
          AND (? IS NULL OR date <= CAST(? AS DATE))
        GROUP BY entity ORDER BY entity
    """, bounds).df()

    window = connection.execute("""
        SELECT MIN(date)::VARCHAR AS lo, MAX(date)::VARCHAR AS hi,
               COUNT(DISTINCT date) AS days
        FROM obs
        WHERE tech = ? AND grain = ?
          AND (? IS NULL OR date >= CAST(? AS DATE))
          AND (? IS NULL OR date <= CAST(? AS DATE))
    """, bounds).df().iloc[0]

    partial = connection.execute("""
        SELECT date::VARCHAR AS date, COUNT(DISTINCT hour) AS jam
        FROM obs
        WHERE tech = ? AND grain = '1H'
          AND (? IS NULL OR date >= CAST(? AS DATE))
          AND (? IS NULL OR date <= CAST(? AS DATE))
        GROUP BY date HAVING COUNT(DISTINCT hour) <> 24 ORDER BY date
    """, [tech, start, start, end, end]).df()

    sources = connection.execute("""
        SELECT source, COUNT(*) AS baris FROM obs
        WHERE tech = ? AND grain = ?
          AND (? IS NULL OR date >= CAST(? AS DATE))
          AND (? IS NULL OR date <= CAST(? AS DATE))
        GROUP BY source ORDER BY source
    """, bounds).df()

    findings = []
    total_days = int(window["days"])
    # Kalau SEMUA cell tidak punya Site ID, itu satu masalah (siteref tidak
    # terpasang), bukan ratusan temuan terpisah. Melaporkannya per cell hanya
    # menenggelamkan temuan lain yang benar-benar spesifik.
    site_missing = sum(
        1 for row in per_cell.itertuples()
        if (pd.isna(row.site_id) or str(row.site_id).strip()
            in {"", "nan", "None", "0", "<NA>"})
    )
    siteref_absent = site_missing == len(per_cell) and len(per_cell) > 0
    for row in per_cell.itertuples():
        if row.hari_bernilai == 0:
            findings.append((row.entity, row.site_id, row.band, row.vendor,
                             "TIDAK MELAPOR", f"kosong seluruh {total_days} hari"))
        elif row.terakhir and row.terakhir < window["hi"]:
            findings.append((row.entity, row.site_id, row.band, row.vendor,
                             "BERHENTI MELAPOR", f"terakhir {row.terakhir}"))
        elif row.pertama and row.pertama > window["lo"]:
            findings.append((row.entity, row.site_id, row.band, row.vendor,
                             "MULAI DI TENGAH", f"pertama {row.pertama}"))
        # pd.NA tidak bisa dievaluasi sebagai boolean, jadi periksa lewat teksnya.
        site_text = "" if pd.isna(row.site_id) else str(row.site_id).strip()
        if site_text in {"", "nan", "None", "0", "<NA>"} and not siteref_absent:
            findings.append((row.entity, site_text, row.band, row.vendor,
                             "TANPA SITE ID", "tidak ketemu di siteref"))

    site_origin = (per_cell.groupby(per_cell["site_source"].fillna("(tidak ada)"))
                   .size().to_dict())
    return {"cells": per_cell, "window": window, "partial": partial,
            "sources": sources, "findings": findings,
            "siteref_absent": siteref_absent, "site_missing": site_missing,
            "site_origin": site_origin}


# ---------------------------------------------------------------- penulisan
def _table(sheet, frame: pd.DataFrame, start_row: int = 1,
           number_format: str = "#,##0.00##") -> int:
    for index, name in enumerate(frame.columns, start=1):
        cell = sheet.cell(start_row, index, str(name))
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="bottom")
    for offset, (_, row) in enumerate(frame.iterrows(), start=start_row + 1):
        for index, value in enumerate(row.tolist(), start=1):
            if isinstance(value, float) and value != value:
                value = None
            elif isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()
            cell = sheet.cell(offset, index, value)
            cell.font = BODY_FONT
            if index > 1 and isinstance(value, (int, float)):
                cell.number_format = number_format
    sheet.column_dimensions["A"].width = 34
    for index in range(2, len(frame.columns) + 1):
        sheet.column_dimensions[get_column_letter(index)].width = 15
    sheet.freeze_panes = sheet.cell(start_row + 1, 2)
    return start_row + len(frame)


def _charts(book: Workbook, daily: pd.DataFrame, kpis: list) -> None:
    data_sheet = book.create_sheet("Harian")
    _table(data_sheet, daily)
    chart_sheet = book.create_sheet("Chart")
    chart_sheet["A1"] = "Chart bulanan"
    chart_sheet["A1"].font = TITLE_FONT
    chart_sheet.column_dimensions["A"].width = 3

    rows = len(daily) + 1
    anchor = 2
    for index, (metric, kind, _factor) in enumerate(kpis, start=2):
        if metric not in daily.columns:
            continue
        stacked = kind == "jumlah" and any(k in metric.lower() for k in STACKED_KEYS)
        chart = BarChart() if stacked else LineChart()
        if stacked:
            chart.type = "col"
        else:
            chart.smooth = False
        chart.title = metric
        chart.y_axis.title = metric
        chart.x_axis.title = "Tanggal"
        chart.height, chart.width = 8.5, 30
        chart.style = 2
        data = Reference(data_sheet, min_col=index, max_col=index,
                         min_row=1, max_row=rows)
        categories = Reference(data_sheet, min_col=1, min_row=2, max_row=rows)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(categories)
        # Tanpa dua baris ini sumbunya bisa hilang sama sekali di Excel.
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart_sheet.add_chart(chart, f"B{anchor}")
        anchor += 18


def _summary(book: Workbook, meta: dict, report: dict, kpis: list) -> None:
    sheet = book.create_sheet("Ringkasan", 0)
    sheet["A1"] = meta["title"]
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = (f"{meta['tech']} · grain {meta['grain']} · dibangun ulang dari arsip "
                   f"pada {datetime.now():%Y-%m-%d %H:%M}")
    sheet["A2"].font = NOTE_FONT

    window = report["window"]
    findings = report["findings"]
    counts: dict[str, int] = {}
    for item in findings:
        counts[item[4]] = counts.get(item[4], 0) + 1

    row = 4
    sheet.cell(row, 1, "Cakupan").font = SUB_FONT
    row += 1
    for key, value in (("Periode", f"{window['lo']} … {window['hi']}"),
                       ("Jumlah hari", int(window["days"])),
                       ("Jumlah cell", len(report["cells"])),
                       ("KPI dalam laporan", len(kpis)),
                       ("Sumber data", ", ".join(
                           f"{r.source} ({r.baris:,} baris)"
                           for r in report["sources"].itertuples())),
                       ("Asal Site ID", ", ".join(
                           f"{key}: {value} cell"
                           for key, value in sorted(report["site_origin"].items())))):
        sheet.cell(row, 1, key).font = BODY_FONT
        sheet.cell(row, 2, value).font = BODY_FONT
        row += 1

    row += 1
    sheet.cell(row, 1, "Pemeriksaan integritas").font = SUB_FONT
    row += 1
    checks = [
        ("Cell tidak melapor sama sekali", counts.get("TIDAK MELAPOR", 0)),
        ("Cell berhenti melapor sebelum akhir periode", counts.get("BERHENTI MELAPOR", 0)),
        ("Cell baru mulai melapor di tengah periode", counts.get("MULAI DI TENGAH", 0)),
        ("Cell tanpa Site ID (siteref maupun kolom MSC)",
         "SEMUA — siteref tidak terpasang dan kolom MSC kosong"
         if report["siteref_absent"] else counts.get("TANPA SITE ID", 0)),
        ("Hari belum penuh 24 jam (grain 1H)", len(report["partial"])),
    ]
    for text, value in checks:
        sheet.cell(row, 1, text).font = BODY_FONT
        cell = sheet.cell(row, 2, value)
        cell.font = BODY_FONT
        # value bisa berupa angka temuan ATAU teks penjelasan (kasus siteref
        # tidak terpasang), jadi bandingkan hanya kalau memang angka.
        severity = value if isinstance(value, int) else (99 if value else 0)
        if severity:
            for column in (1, 2):
                sheet.cell(row, column).fill = WARN_FILL if severity < 5 else BAD_FILL
        else:
            sheet.cell(row, 2).fill = GOOD_FILL
        row += 1
    if findings:
        sheet.cell(row, 1, "Rinciannya ada di sheet Integritas.").font = NOTE_FONT
        row += 1

    row += 1
    sheet.cell(row, 1, "Cara angka ini dihitung").font = SUB_FONT
    row += 1
    for line in (
        "KPI rasio dihitung SUM(Num) / SUM(Den) untuk seluruh periode, bukan "
        "rata-rata rasio per cell.",
        "Perbedaannya bukan teoretis: pada data CCH Februari, rata-rata rasio per "
        "cell membuat DL User Throughput tampil +102% (13,46 vs 6,64), QPSK Rate "
        "+7,6%, dan Last TTI Ratio -10,7%.",
        "KPI volume (Payload, VoLTE Traffic, Connected User) dijumlahkan.",
        "Workbook ini dibangun dari nol setiap bulan langsung dari arsip — tidak "
        "ada sheet yang diwarisi dari bulan sebelumnya, jadi tidak ada tanggal, "
        "rumus, atau baris yang bisa tertinggal.",
        "Kolom sumber di atas menunjukkan asal baris: daily_auto (tarikan rutin), "
        "manual (file yang di-drop), ssv (tambalan dari workbook SSV).",
    ):
        cell = sheet.cell(row, 1, line)
        cell.font = NOTE_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        sheet.row_dimensions[row].height = 26
        row += 1

    sheet.column_dimensions["A"].width = 48
    for index in range(2, 8):
        sheet.column_dimensions[get_column_letter(index)].width = 16


def _integrity_sheet(book: Workbook, report: dict) -> None:
    sheet = book.create_sheet("Integritas")
    sheet["A1"] = "Temuan per cell"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = ("Cell yang tidak melapor, berhenti melapor, mulai di tengah "
                   "periode, atau tidak ada di siteref.")
    sheet["A2"].font = NOTE_FONT

    headers = ["Cell", "Site ID", "Band", "Vendor", "Temuan", "Keterangan"]
    for index, text in enumerate(headers, start=1):
        cell = sheet.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT

    if not report["findings"]:
        sheet.cell(5, 1, "Tidak ada temuan.").font = BODY_FONT
    for offset, item in enumerate(report["findings"], start=5):
        for index, value in enumerate(item, start=1):
            if value is None or (not isinstance(value, str) and pd.isna(value)):
                value = ""
            cell = sheet.cell(offset, index, value)
            cell.font = BODY_FONT
        fill = BAD_FILL if item[4] == "TIDAK MELAPOR" else WARN_FILL
        for index in range(1, 7):
            sheet.cell(offset, index).fill = fill

    for index, width in enumerate([30, 20, 10, 12, 22, 34], start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A5"


def build(archive: Path, tech: str, grain: str, start, end, title: str,
          out: Path) -> Path:
    connection = connect(archive)
    try:
        kpis = available_kpis(connection, tech, grain, start, end)
        if not kpis:
            raise SystemExit("Tidak ada KPI standar yang tersedia di cakupan itu.")
        report = integrity(connection, tech, grain, start, end)
        per_site = aggregate(connection, tech, grain, start, end, kpis, "site_id")
        per_band = aggregate(connection, tech, grain, start, end, kpis, "band")
        daily = daily_series(connection, tech, grain, start, end, kpis)
    finally:
        connection.close()

    book = Workbook()
    book.remove(book["Sheet"])
    _charts(book, daily, kpis)

    site_sheet = book.create_sheet("Per Site", 1)
    per_site = per_site.rename(columns={"dim": "Site ID"})
    _table(site_sheet, per_site)

    band_sheet = book.create_sheet("Per Band", 2)
    per_band = per_band.rename(columns={"dim": "Band"})
    _table(band_sheet, per_band)

    _integrity_sheet(book, report)
    _summary(book, {"title": title, "tech": tech, "grain": grain}, report, kpis)
    book.active = 0

    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out, report, kpis, daily


def main() -> None:
    parser = argparse.ArgumentParser(description="Laporan bulanan dari arsip")
    parser.add_argument("--archive", default="./archive")
    parser.add_argument("--tech", default="4G_XL")
    parser.add_argument("--grain", default="1d")
    parser.add_argument("--start", default=None)
    parser.add_argument("--end", default=None)
    parser.add_argument("--title", default="Laporan KPI Bulanan")
    parser.add_argument("--out", default="Dashboard_Bulanan.xlsx")
    args = parser.parse_args()

    path, report, kpis, daily = build(
        Path(args.archive), args.tech, args.grain, args.start, args.end,
        args.title, Path(args.out))

    window = report["window"]
    print(f"{args.title}")
    print(f"  periode : {window['lo']} … {window['hi']} ({int(window['days'])} hari)")
    print(f"  cell    : {len(report['cells'])}")
    print(f"  KPI     : {len(kpis)}")
    print(f"  sumber  : " + ", ".join(f"{r.source} ({r.baris:,})"
                                      for r in report["sources"].itertuples()))
    counts: dict[str, int] = {}
    for item in report["findings"]:
        counts[item[4]] = counts.get(item[4], 0) + 1
    print("\n  Integritas:")
    for key in ("TIDAK MELAPOR", "BERHENTI MELAPOR", "MULAI DI TENGAH", "TANPA SITE ID"):
        print(f"    {key:20s} {counts.get(key, 0)}")
    print(f"\n-> {path}")


if __name__ == "__main__":
    main()
