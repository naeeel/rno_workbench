# [F1] dipindah dari arsip_kpi_pmows/flash_report.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
flash_report.py — laporan kilat KPI untuk RNO
==============================================

Bedanya dengan ekspor biasa: yang diserahkan bukan tumpukan angka, melainkan
angka yang sudah dibandingkan, diurutkan, dan diberi konteks. RNO membuka
berkas ini dan langsung tahu apa yang berubah dan di mana — tanpa membuat
pivot sendiri.

Isi:
    Ringkasan     cakupan, asal data, dan angka utama periode ini vs sebelumnya
    Sorotan       cell yang paling banyak berubah, naik maupun turun
    Per Site      satu baris per site, tiap KPI satu kolom, dengan delta
    Per Band      idem per band
    Harian        deret harian (sumber chart)
    Chart         satu chart per KPI
    Integritas    cell yang tidak melapor, berhenti, atau mulai di tengah
    Kamus KPI     arti tiap kolom dan cara menghitungnya

Yang sengaja TIDAK dilakukan: memberi vonis lulus/gagal. Ambang penilaian ada
di SSV dan laporan SSH, dan menyalinnya ke sini hanya menciptakan definisi
kedua yang akan menyimpang.

Pemakaian:
    python flash_report.py --archive ./archive --tech 4G_XL --grain 1d \\
           --sampai 2026-08-21 --hari 7 --out Flash_Report.xlsx
"""

from __future__ import annotations

import argparse
from datetime import datetime, timedelta
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from core import theme as T

_S = T.excel_styles()
HEAD_FILL, HEAD_FONT = _S["head_fill"], _S["head_font"]
BODY_FONT, TITLE_FONT = _S["body"], _S["title"]
SUB_FONT, NOTE_FONT = _S["sub"], _S["note"]
GOOD_FILL, WARN_FILL, BAD_FILL = _S["good"], _S["warn"], _S["bad"]
BAND_FILL = _S["band"]

#: KPI yang SUDAH DIKETAHUI sifatnya: pengali untuk mengubah rasio jadi
#: persen, dan arah mana yang berarti membaik. Sisanya ditemukan sendiri dari
#: arsip — lihat discover().
#:
#: 'rasio' = SUM(num)/SUM(den); 'jumlah' = SUM(value).
KPIS: list[tuple[str, str, float, str]] = [
    ("4G_Total Payload GB", "jumlah", 1.0, "naik"),
    ("4G_VoLTE Traffic (Erl)", "jumlah", 1.0, "naik"),
    ("4G_Connected User", "jumlah", 1.0, "naik"),
    ("4G_DL Resource Block Utilizing Rate", "rasio", 100.0, "turun"),
    ("4G_Cell_CQI", "rasio", 1.0, "naik"),
    ("4G_Downlink User Throughput", "rasio", 1.0, "naik"),
    ("4G_Cell_Handover Success Rate Inter and Intra_Frequency", "rasio", 100.0, "naik"),
    ("4G_Cell_QPSK Rate", "rasio", 100.0, "turun"),
    ("4G_LERABDropRate", "rasio", 100.0, "turun"),
    ("2G_Voice Traffic Volume", "jumlah", 1.0, "naik"),
    ("2G_Cell_Call Setup Success Rate", "rasio", 100.0, "naik"),
]

#: KPI yang tersimpan sebagai nilai JADI per cell (bukan counter yang boleh
#: dijumlah): persentase ketersediaan dan level daya dalam dBm. Menjumlahkan
#: keduanya menghasilkan angka tak bermakna — NAV 543 cell akan jadi 54.300%,
#: dan RSSI dalam dBm sama sekali tidak boleh dijumlah maupun dirata-rata
#: secara aritmatika karena skalanya logaritmik.
JANGAN_DIJUMLAH = ("nav", "rssi", "avail")


#: Pola nama untuk menebak arah "membaik" pada KPI yang tidak ada di daftar
#: di atas. Hanya dipakai kalau polanya cocok — kalau tidak, arahnya dibiarkan
#: kosong dan kolom Arah diisi tanda hubung. Menebak arah yang salah lebih
#: berbahaya daripada tidak menebak: KPI yang membaik akan dilaporkan
#: memburuk, dan sebaliknya.
LEBIH_RENDAH_LEBIH_BAIK = (
    "drop", "loss", "bler", "qpsk", "interference", "latency", "rssi",
    "utilizing", "utilization", "last tti", "average ta",
)
LEBIH_TINGGI_LEBIH_BAIK = (
    "success rate", "cssr", "cqi", "throughput", "payload", "traffic",
    "availability", "nav", "user", "rank", "efficiency",
)


def tebak_arah(metric: str) -> str:
    """Kembalikan 'naik', 'turun', atau '' kalau tidak yakin."""
    lower = metric.lower()
    # Diperiksa yang "lebih rendah lebih baik" LEBIH DULU: banyak nama memuat
    # kata "rate" sekaligus "drop", dan yang menentukan artinya adalah "drop".
    if any(key in lower for key in LEBIH_RENDAH_LEBIH_BAIK):
        return "turun"
    if any(key in lower for key in LEBIH_TINGGI_LEBIH_BAIK):
        return "naik"
    return ""


def discover(connection, tech: str, grain: str, window: tuple) -> list:
    """
    Susun daftar KPI dari ISI ARSIP, bukan dari daftar tetap.

    KPI yang sudah ada di KPIS memakai pengali dan arah yang tercatat di sana.
    Sisanya dipakai apa adanya (pengali 1) dengan arah ditebak dari namanya —
    dan dibiarkan kosong kalau tidak yakin.

    Pengali sengaja TIDAK ditebak. Rasio bisa tersimpan sebagai pecahan (0-1)
    atau sudah dalam persen, dan menebaknya salah akan menggeser angka 100
    kali lipat tanpa ada yang terlihat aneh.
    """
    known = {item[0]: item for item in KPIS}
    rows = connection.execute("""
        SELECT base_metric,
               BOOL_OR(role = 'NUM') AND BOOL_OR(role = 'DEN') AS rasio,
               COUNT(value) AS terisi
        FROM obs
        WHERE tech = ? AND grain = ?
          AND date BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
          AND value IS NOT NULL
        GROUP BY base_metric
        HAVING COUNT(value) > 0
        ORDER BY base_metric
    """, [tech, grain, window[0], window[1]]).df()

    hasil: list[tuple[str, str, float, str]] = []
    for row in rows.itertuples():
        if row.base_metric in known:
            hasil.append(known[row.base_metric])
            continue
        lower = row.base_metric.lower()
        if not row.rasio and any(key in lower for key in JANGAN_DIJUMLAH):
            # Ditandai 'rata' supaya tidak dijumlah. Untuk dBm ini pun masih
            # kompromi — rata-rata aritmatika dBm tidak benar secara fisika,
            # tapi jauh lebih tidak menyesatkan daripada penjumlahan.
            hasil.append((row.base_metric, "rata", 1.0,
                          tebak_arah(row.base_metric)))
            continue
        hasil.append((row.base_metric,
                      "rasio" if row.rasio else "jumlah",
                      1.0,
                      tebak_arah(row.base_metric)))
    # KPI yang sudah dikenal ditaruh di depan supaya yang paling sering
    # dilihat tidak terkubur di bawah puluhan lainnya.
    hasil.sort(key=lambda item: (item[0] not in known, item[0]))
    return hasil

#: Penjelasan singkat untuk sheet Kamus. Tanpa ini, kolom seperti "QPSK Rate"
#: hanya bermakna bagi yang sudah tahu.
ARTI = {
    "4G_Total Payload GB": "Total data yang dilewatkan sel, dalam GB. Naik = trafik bertambah.",
    "4G_VoLTE Traffic (Erl)": "Trafik panggilan VoLTE dalam Erlang.",
    "4G_Connected User": "Jumlah pengguna yang terhubung.",
    "4G_DL Resource Block Utilizing Rate": "Persentase sumber daya radio downlink terpakai. Tinggi terus = mendekati jenuh.",
    "4G_Cell_CQI": "Mutu kanal yang dilaporkan perangkat, skala 0-15. Makin tinggi makin baik.",
    "4G_Downlink User Throughput": "Kecepatan unduh yang dirasakan pengguna.",
    "4G_Cell_Handover Success Rate Inter and Intra_Frequency": "Keberhasilan serah terima antar sel.",
    "4G_Cell_QPSK Rate": "Porsi transmisi memakai modulasi terendah. Tinggi = mutu radio buruk.",
    "4G_LERABDropRate": "Persentase sesi data yang putus.",
    "2G_Voice Traffic Volume": "Trafik suara 2G dalam Erlang.",
    "2G_Cell_Call Setup Success Rate": "Keberhasilan pembangunan panggilan 2G.",
}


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


def value_expr(kind: str, factor: float) -> str:
    if kind == "rasio":
        return ("SUM(CASE WHEN role = 'NUM' THEN value END) / "
                f"NULLIF(SUM(CASE WHEN role = 'DEN' THEN value END), 0) * {factor}")
    if kind == "rata":
        return f"AVG(CASE WHEN role NOT IN ('NUM','DEN') THEN value END) * {factor}"
    return f"SUM(CASE WHEN role NOT IN ('NUM','DEN') THEN value END) * {factor}"


def available(connection, tech: str, grain: str, window: tuple) -> list:
    present = connection.execute("""
        SELECT DISTINCT base_metric FROM obs
        WHERE tech = ? AND grain = ? AND date BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
          AND value IS NOT NULL
    """, [tech, grain, window[0], window[1]]).df()["base_metric"].tolist()
    return [item for item in KPIS if item[0] in set(present)]


def aggregate(connection, tech: str, grain: str, window: tuple, kpis: list,
              dimension: str | None) -> pd.DataFrame:
    frames = []
    for metric, kind, factor, _arah in kpis:
        select = (f"CAST({dimension} AS VARCHAR) AS dim," if dimension
                  else "'SELURUH CLUSTER' AS dim,")
        group = f"{dimension}," if dimension else ""
        frame = connection.execute(f"""
            SELECT {select} {value_expr(kind, factor)} AS val
            FROM obs
            WHERE tech = ? AND grain = ? AND base_metric = ?
              AND date BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
            GROUP BY {group} 1
        """, [tech, grain, metric, window[0], window[1]]).df()
        frames.append(frame.rename(columns={"val": metric}).set_index("dim"))
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, axis=1)


def daily(connection, tech: str, grain: str, window: tuple, kpis: list) -> pd.DataFrame:
    frames = []
    for metric, kind, factor, _arah in kpis:
        frame = connection.execute(f"""
            SELECT date, {value_expr(kind, factor)} AS val
            FROM obs
            WHERE tech = ? AND grain = ? AND base_metric = ?
              AND date BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
            GROUP BY date ORDER BY date
        """, [tech, grain, metric, window[0], window[1]]).df()
        frames.append(frame.rename(columns={"val": metric}).set_index("date"))
    return pd.concat(frames, axis=1).reset_index() if frames else pd.DataFrame()


def integrity(connection, tech: str, grain: str, window: tuple) -> dict:
    per_cell = connection.execute("""
        SELECT entity,
               ANY_VALUE(site_id) AS site_id,
               ANY_VALUE(CAST(band AS VARCHAR)) AS band,
               COUNT(DISTINCT CASE WHEN value IS NOT NULL THEN date END) AS hari,
               MIN(CASE WHEN value IS NOT NULL THEN date END)::VARCHAR AS pertama,
               MAX(CASE WHEN value IS NOT NULL THEN date END)::VARCHAR AS terakhir
        FROM obs
        WHERE tech = ? AND grain = ? AND date BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
        GROUP BY entity ORDER BY entity
    """, [tech, grain, window[0], window[1]]).df()
    sources = connection.execute("""
        SELECT source, COUNT(*) AS baris FROM obs
        WHERE tech = ? AND grain = ? AND date BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
        GROUP BY source ORDER BY source
    """, [tech, grain, window[0], window[1]]).df()

    temuan = []
    for row in per_cell.itertuples():
        if row.hari == 0:
            temuan.append((row.entity, row.site_id, row.band, "TIDAK MELAPOR",
                           "kosong sepanjang periode"))
        elif row.terakhir and row.terakhir < window[1]:
            temuan.append((row.entity, row.site_id, row.band, "BERHENTI MELAPOR",
                           f"terakhir {row.terakhir}"))
        elif row.pertama and row.pertama > window[0]:
            temuan.append((row.entity, row.site_id, row.band, "MULAI DI TENGAH",
                           f"pertama {row.pertama}"))
    return {"cells": per_cell, "sources": sources, "temuan": temuan}


def movers(now: pd.DataFrame, prev: pd.DataFrame, kpis: list,
           top: int = 8) -> list[dict]:
    """
    Cari perubahan terbesar per site. Diurutkan berdasarkan persentase, bukan
    selisih mutlak — site kecil yang trafiknya jatuh separuh lebih layak
    dilihat daripada site besar yang bergeser 1%.
    """
    hasil = []
    for metric, _kind, _factor, arah in kpis:
        if metric not in now.columns or metric not in prev.columns:
            continue
        gabung = pd.DataFrame({"kini": now[metric], "lalu": prev[metric]}).dropna()
        gabung = gabung[gabung["lalu"].abs() > 1e-9]
        if gabung.empty:
            continue
        gabung["delta"] = gabung["kini"] - gabung["lalu"]
        gabung["persen"] = gabung["delta"] / gabung["lalu"].abs() * 100
        # Perubahan di bawah 5% umumnya derau harian, bukan kejadian.
        gabung = gabung[gabung["persen"].abs() >= 5]
        for dim, row in gabung.reindex(
                gabung["persen"].abs().sort_values(ascending=False).index
        ).head(top).iterrows():
            if arah:
                membaik = (row["delta"] > 0) if arah == "naik" else (row["delta"] < 0)
                label = "membaik" if membaik else "memburuk"
            else:
                label = "—"
            hasil.append({
                "metric": metric, "dim": dim, "lalu": row["lalu"],
                "kini": row["kini"], "delta": row["delta"],
                "persen": row["persen"], "arah": label,
            })
    return hasil


# ---------------------------------------------------------------- penulisan
def _table(sheet, frame: pd.DataFrame, start: int = 1, index_name: str = "") -> int:
    headers = [index_name or frame.index.name or ""] + [str(c) for c in frame.columns]
    for index, text in enumerate(headers, start=1):
        cell = sheet.cell(start, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="bottom")
    for offset, (key, row) in enumerate(frame.iterrows(), start=start + 1):
        sheet.cell(offset, 1, str(key)).font = BODY_FONT
        for index, value in enumerate(row.tolist(), start=2):
            # pd.NA maupun NaN sama-sama tidak bisa ditulis openpyxl, dan
            # pd.NA bahkan tidak bisa dibandingkan dengan == tanpa exception.
            if value is pd.NA or (isinstance(value, float) and value != value):
                value = None
            cell = sheet.cell(offset, index, value)
            cell.font = BODY_FONT
            if isinstance(value, (int, float)):
                cell.number_format = "#,##0.00##"
    sheet.column_dimensions["A"].width = 26
    for index in range(2, len(headers) + 1):
        sheet.column_dimensions[get_column_letter(index)].width = 17
    sheet.freeze_panes = sheet.cell(start + 1, 2)
    return start + len(frame)


def build(archive: Path, tech: str, grain: str, sampai: str, hari: int,
          out: Path, title: str, semua: bool = True) -> tuple:
    akhir = datetime.fromisoformat(sampai).date()
    awal = akhir - timedelta(days=hari - 1)
    lalu_akhir = awal - timedelta(days=1)
    lalu_awal = lalu_akhir - timedelta(days=hari - 1)
    kini = (awal.isoformat(), akhir.isoformat())
    lalu = (lalu_awal.isoformat(), lalu_akhir.isoformat())

    connection = connect(archive)
    try:
        kpis = (discover(connection, tech, grain, kini) if semua
                else available(connection, tech, grain, kini))
        if not kpis:
            raise SystemExit("Tidak ada KPI standar di cakupan itu.")
        total_kini = aggregate(connection, tech, grain, kini, kpis, None)
        total_lalu = aggregate(connection, tech, grain, lalu, kpis, None)
        site_kini = aggregate(connection, tech, grain, kini, kpis, "site_id")
        site_lalu = aggregate(connection, tech, grain, lalu, kpis, "site_id")
        band_kini = aggregate(connection, tech, grain, kini, kpis, "band")
        tren = daily(connection, tech, grain,
                     (lalu[0], kini[1]), kpis)
        cek = integrity(connection, tech, grain, kini)
    finally:
        connection.close()

    sorotan = movers(site_kini, site_lalu, kpis)

    book = Workbook()
    book.remove(book["Sheet"])

    # ----- Ringkasan
    sheet = book.create_sheet("Ringkasan")
    sheet["A1"] = title
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = (f"{tech} · {grain} · periode {kini[0]} … {kini[1]} "
                   f"({hari} hari) · dibuat {datetime.now():%Y-%m-%d %H:%M}")
    sheet["A2"].font = NOTE_FONT

    row = 4
    sheet.cell(row, 1, "Angka utama").font = SUB_FONT
    row += 1
    for index, text in enumerate(
            ["KPI", f"Periode ini ({kini[0]}…{kini[1]})",
             f"Periode sebelumnya ({lalu[0]}…{lalu[1]})", "Selisih", "Selisih %",
             "Arah"], start=1):
        cell = sheet.cell(row, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="bottom")
    row += 1
    for metric, _kind, _factor, arah in kpis:
        a = total_kini[metric].iloc[0] if metric in total_kini.columns else None
        b = total_lalu[metric].iloc[0] if metric in total_lalu.columns else None
        selisih = (a - b) if (a is not None and b is not None
                              and a == a and b == b) else None
        persen = (selisih / abs(b) * 100) if selisih is not None and b else None
        sheet.cell(row, 1, metric).font = BODY_FONT
        for index, value in ((2, a), (3, b), (4, selisih)):
            cell = sheet.cell(row, index, value)
            cell.font = BODY_FONT
            cell.number_format = "#,##0.00##"
        cell = sheet.cell(row, 5, persen)
        cell.font = BODY_FONT
        cell.number_format = "+0.0;-0.0"
        if selisih is not None and arah:
            membaik = (selisih > 0) if arah == "naik" else (selisih < 0)
            label = "membaik" if membaik else "memburuk"
            verdict = sheet.cell(row, 6, label)
            verdict.font = BODY_FONT
            if persen is not None and abs(persen) >= 5:
                verdict.fill = GOOD_FILL if membaik else BAD_FILL
        elif selisih is not None:
            # Arah tidak diketahui — angkanya tetap ditampilkan, vonisnya
            # tidak. Lihat sheet Kamus KPI.
            cell = sheet.cell(row, 6, "—")
            cell.font = NOTE_FONT
        row += 1

    row += 1
    sheet.cell(row, 1, "Asal dan kelengkapan data").font = SUB_FONT
    row += 1
    counts: dict[str, int] = {}
    for item in cek["temuan"]:
        counts[item[3]] = counts.get(item[3], 0) + 1
    for key, value in (
        ("Jumlah cell", len(cek["cells"])),
        ("Sumber baris", ", ".join(f"{r.source} ({r.baris:,})"
                                   for r in cek["sources"].itertuples())),
        ("Cell tidak melapor", counts.get("TIDAK MELAPOR", 0)),
        ("Cell berhenti melapor", counts.get("BERHENTI MELAPOR", 0)),
        ("Cell mulai di tengah", counts.get("MULAI DI TENGAH", 0)),
    ):
        sheet.cell(row, 1, key).font = BODY_FONT
        cell = sheet.cell(row, 2, value)
        cell.font = BODY_FONT
        if isinstance(value, int) and value and "Cell " in key:
            cell.fill = WARN_FILL
        row += 1

    row += 1
    sheet.cell(row, 1, "Cara angka ini dihitung").font = SUB_FONT
    row += 1
    for line in (
        "KPI rasio dihitung SUM(Num)/SUM(Den) untuk seluruh periode — bukan "
        "rata-rata rasio per cell. Rata-rata rasio memberi bobot sama pada cell "
        "bertrafik besar dan kecil.",
        "KPI volume dijumlahkan.",
        "Periode pembanding adalah rentang dengan panjang sama tepat sebelum "
        "periode ini, jadi selisihnya tidak terpengaruh perbedaan jumlah hari.",
        "Laporan ini TIDAK memberi vonis lulus atau gagal. Ambang penilaian ada "
        "di SSV dan laporan SSH; menyalinnya ke sini hanya menciptakan definisi "
        "kedua yang akan menyimpang.",
        "Kolom Arah menandai apakah perubahan mengarah membaik atau memburuk "
        "menurut sifat KPI-nya — untuk QPSK dan Drop Rate, turun berarti membaik.",
    ):
        cell = sheet.cell(row, 1, line)
        cell.font = NOTE_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        sheet.row_dimensions[row].height = 30
        row += 1
    sheet.column_dimensions["A"].width = 48
    for index in range(2, 7):
        sheet.column_dimensions[get_column_letter(index)].width = 20

    # ----- Sorotan
    high = book.create_sheet("Sorotan")
    high["A1"] = "Perubahan terbesar per site"
    high["A1"].font = TITLE_FONT
    high["A2"] = ("Diurutkan berdasarkan persentase, bukan selisih mutlak — site "
                  "kecil yang jatuh separuh lebih layak dilihat daripada site besar "
                  "yang bergeser 1%. Perubahan di bawah 5% tidak ditampilkan.")
    high["A2"].font = NOTE_FONT
    for index, text in enumerate(
            ["KPI", "Site", "Periode lalu", "Periode ini", "Selisih",
             "Selisih %", "Arah"], start=1):
        cell = high.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    if not sorotan:
        high.cell(5, 1, "Tidak ada perubahan di atas 5%.").font = BODY_FONT
    metric_now = None
    row = 5
    for item in sorotan:
        if item["metric"] != metric_now:
            metric_now = item["metric"]
            cell = high.cell(row, 1, metric_now)
            cell.font = Font(name=T.XL_FONT, bold=True, size=10)
            for column in range(1, 8):
                high.cell(row, column).fill = BAND_FILL
            row += 1
        high.cell(row, 2, item["dim"]).font = BODY_FONT
        for index, key in ((3, "lalu"), (4, "kini"), (5, "delta")):
            cell = high.cell(row, index, item[key])
            cell.font, cell.number_format = BODY_FONT, "#,##0.00##"
        cell = high.cell(row, 6, item["persen"])
        cell.font, cell.number_format = BODY_FONT, "+0.0;-0.0"
        verdict = high.cell(row, 7, item["arah"])
        verdict.font = BODY_FONT
        if item["arah"] == "membaik":
            verdict.fill = GOOD_FILL
        elif item["arah"] == "memburuk":
            verdict.fill = BAD_FILL
        row += 1
    for index, width in enumerate([34, 26, 15, 15, 14, 11, 12], start=1):
        high.column_dimensions[get_column_letter(index)].width = width
    high.freeze_panes = "A5"

    # ----- Per Site (dengan delta)
    site_sheet = book.create_sheet("Per Site")
    gabung = site_kini.copy()
    for metric, _k, _f, _a in kpis:
        if metric in site_lalu.columns:
            gabung[f"{metric} Δ%"] = (
                (site_kini[metric] - site_lalu[metric])
                / site_lalu[metric].abs().replace(0, pd.NA) * 100)
    _table(site_sheet, gabung.sort_index(), index_name="Site ID")

    band_sheet = book.create_sheet("Per Band")
    _table(band_sheet, band_kini.sort_index(), index_name="Band")

    # ----- Harian + Chart
    data_sheet = book.create_sheet("Harian")
    tren_indexed = tren.set_index("date")
    _table(data_sheet, tren_indexed, index_name="Tanggal")
    chart_sheet = book.create_sheet("Chart")
    chart_sheet["A1"] = "Tren harian"
    chart_sheet["A1"].font = TITLE_FONT
    chart_sheet.column_dimensions["A"].width = 3
    anchor = 2
    for index, (metric, _k, _f, _a) in enumerate(kpis, start=2):
        if metric not in tren_indexed.columns:
            continue
        chart = LineChart()
        chart.title = metric
        chart.y_axis.title = metric
        chart.x_axis.title = "Tanggal"
        chart.height, chart.width = 8.5, 30
        chart.smooth = False
        data = Reference(data_sheet, min_col=index, max_col=index,
                         min_row=1, max_row=len(tren_indexed) + 1)
        cats = Reference(data_sheet, min_col=1, min_row=2,
                         max_row=len(tren_indexed) + 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        # Tanpa dua baris ini sumbunya bisa hilang sama sekali di Excel.
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart_sheet.add_chart(chart, f"B{anchor}")
        anchor += 18

    # ----- Integritas
    integ = book.create_sheet("Integritas")
    integ["A1"] = "Temuan per cell"
    integ["A1"].font = TITLE_FONT
    for index, text in enumerate(["Cell", "Site ID", "Band", "Temuan",
                                  "Keterangan"], start=1):
        cell = integ.cell(3, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    if not cek["temuan"]:
        integ.cell(4, 1, "Tidak ada temuan.").font = BODY_FONT
    for offset, item in enumerate(cek["temuan"], start=4):
        for index, value in enumerate(item, start=1):
            if value is pd.NA or value is None or (
                    isinstance(value, float) and value != value):
                value = ""
            cell = integ.cell(offset, index, value)
            cell.font = BODY_FONT
            cell.fill = BAD_FILL if item[3] == "TIDAK MELAPOR" else WARN_FILL
    for index, width in enumerate([30, 22, 10, 22, 30], start=1):
        integ.column_dimensions[get_column_letter(index)].width = width
    integ.freeze_panes = "A4"

    # ----- Kamus KPI
    kamus = book.create_sheet("Kamus KPI")
    kamus["A1"] = "Arti kolom dan cara menghitungnya"
    kamus["A1"].font = TITLE_FONT
    for index, text in enumerate(["KPI", "Arti", "Cara hitung",
                                  "Arah membaik"], start=1):
        cell = kamus.cell(3, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for offset, (metric, kind, factor, arah) in enumerate(kpis, start=4):
        kamus.cell(offset, 1, metric).font = BODY_FONT
        cell = kamus.cell(offset, 2, ARTI.get(metric, ""))
        cell.font = BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cara = ("SUM(Num)/SUM(Den)" + (f" × {factor:g}" if factor != 1 else "")
                if kind == "rasio"
                else ("RATA-RATA nilai" if kind == "rata" else "SUM nilai"))
        kamus.cell(offset, 3, cara).font = BODY_FONT
        kamus.cell(offset, 4, arah or "belum ditentukan").font = BODY_FONT
        kamus.row_dimensions[offset].height = 30
    for index, width in enumerate([44, 66, 24, 14], start=1):
        kamus.column_dimensions[get_column_letter(index)].width = width

    book.active = 0
    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out, kpis, cek, sorotan, kini, lalu


def main() -> None:
    parser = argparse.ArgumentParser(description="Laporan kilat KPI untuk RNO")
    parser.add_argument("--archive", required=True)
    parser.add_argument("--tech", default="4G_XL")
    parser.add_argument("--grain", default="1d")
    parser.add_argument("--sampai", required=True, help="tanggal akhir YYYY-MM-DD")
    parser.add_argument("--hari", type=int, default=7)
    parser.add_argument("--judul", default="Flash Report KPI")
    parser.add_argument("--out", default="Flash_Report.xlsx")
    parser.add_argument("--kpi-terpilih", action="store_true",
                        help="hanya KPI utama, bukan semua yang ada di arsip")
    args = parser.parse_args()

    path, kpis, cek, sorotan, kini, lalu = build(
        Path(args.archive), args.tech, args.grain, args.sampai, args.hari,
        Path(args.out), args.judul, semua=not args.kpi_terpilih)

    print(f"Periode ini      : {kini[0]} … {kini[1]}")
    print(f"Pembanding       : {lalu[0]} … {lalu[1]}")
    tanpa_arah = sum(1 for item in kpis if not item[3])
    print(f"KPI              : {len(kpis)}"
          + (f" ({tanpa_arah} arahnya belum ditentukan)" if tanpa_arah else ""))
    print(f"Cell             : {len(cek['cells'])}")
    print(f"Sorotan (>=5%)   : {len(sorotan)} perubahan")
    memburuk = sum(1 for s in sorotan if s["arah"] == "memburuk")
    print(f"  memburuk       : {memburuk}")
    print(f"  membaik        : {len(sorotan) - memburuk}")
    print(f"Temuan integritas: {len(cek['temuan'])}")
    print(f"\n-> {path}")


if __name__ == "__main__":
    main()
