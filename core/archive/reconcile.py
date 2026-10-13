# [F1] dipindah dari arsip_kpi_pmows/reconcile.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
reconcile.py — bandingkan arsip dengan workbook lama
=====================================================

Menjawab satu pertanyaan: kalau KPI dihitung ulang dari arsip, apakah
angkanya sama dengan yang selama ini muncul di dashboard lama — dan kalau
berbeda, apakah selisihnya bisa dijelaskan?

Yang dibandingkan adalah dua CARA MENGHITUNG, bukan dua sumber data:

    benar  : SUM(Num) / SUM(Den)      <- yang dipakai arsip
    lama   : AVG(Num / Den per cell)  <- yang dipakai pivot workbook lama

Keduanya dihitung dari baris yang sama persis, jadi selisih yang muncul
murni berasal dari metode. Ini penting: kalau data sumbernya berbeda,
selisihnya tidak bisa ditafsirkan.

Selisih itu diterjemahkan ke konsekuensi yang bisa ditindaklanjuti: pada
ambang KPI berapa sebuah nilai yang sebenarnya LULUS akan tampil sebagai
GAGAL, atau sebaliknya.

Pemakaian:
    python reconcile.py --archive ./archive --tech 4G_XL --grain 1d \\
           --start 2026-01-20 --end 2026-02-20 --out Rekonsiliasi.xlsx
"""

from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook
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

# Ambang yang dipakai laporan SSH/SSV, untuk menunjukkan konsekuensi selisih.
# Arah 'atas' = lulus bila nilai >= ambang; 'bawah' = lulus bila <= ambang.
THRESHOLDS: dict[str, tuple[float, str]] = {
    "4G_Cell_CQI": (8.5, "atas"),
    "4G_Cell_QPSK Rate": (40.0, "bawah"),
    "4G_Cell_Last TTI Ratio": (20.0, "bawah"),
    "4G_DL Resource Block Utilizing Rate": (70.0, "bawah"),
    "4G_Cell_Handover Success Rate Inter and Intra_Frequency": (98.0, "atas"),
}

SQL = """
WITH filtered AS (
    SELECT * FROM obs
    WHERE tech = ? AND grain = ?
      AND (? IS NULL OR date >= CAST(? AS DATE))
      AND (? IS NULL OR date <= CAST(? AS DATE))
      AND role IN ('NUM', 'DEN')
),
per_cell AS (
    SELECT base_metric, date, entity,
           SUM(CASE WHEN role = 'NUM' THEN value END) AS num,
           SUM(CASE WHEN role = 'DEN' THEN value END) AS den
    FROM filtered GROUP BY base_metric, date, entity
)
SELECT base_metric                                            AS metric,
       COUNT(*)                                               AS cell_days,
       SUM(num) / NULLIF(SUM(den), 0)                         AS benar,
       AVG(CASE WHEN den > 0 THEN num / den END)              AS lama,
       COUNT(CASE WHEN den > 0 THEN 1 END)                    AS cell_days_valid
FROM per_cell
WHERE num IS NOT NULL AND den IS NOT NULL
GROUP BY base_metric
HAVING SUM(den) > 0
ORDER BY base_metric
"""


def compare(archive: Path, tech: str, grain: str, start, end) -> pd.DataFrame:
    connection = duckdb.connect()
    try:
        connection.execute(
            f"""
            CREATE VIEW obs AS
            SELECT * FROM read_parquet('{archive.as_posix()}/**/*.parquet',
                                       hive_partitioning = 1, union_by_name = true)
            """
        )
        frame = connection.execute(
            SQL, [tech, grain, start, start, end, end]
        ).df()
    finally:
        connection.close()

    frame["selisih"] = frame["lama"] - frame["benar"]
    frame["selisih_%"] = frame.apply(
        lambda row: (row["selisih"] / row["benar"] * 100)
        if row["benar"] not in (0, None) and row["benar"] == row["benar"] else float("nan"),
        axis=1,
    )
    frame["arah"] = frame["selisih"].apply(
        lambda value: "" if value != value or abs(value) < 1e-12
        else ("metode lama LEBIH TINGGI" if value > 0 else "metode lama LEBIH RENDAH"))
    return frame


def flip_zone(row) -> str:
    """
    Terjemahkan bias metode jadi konsekuensi: pada nilai sebenarnya berapa
    sebuah cell akan salah divonis kalau memakai metode lama.
    """
    metric = row["metric"]
    if metric not in THRESHOLDS:
        return ""
    ratio = row["selisih_%"]
    if ratio != ratio or abs(ratio) < 0.01:
        return ""
    threshold, direction = THRESHOLDS[metric]
    true_at_flip = threshold / (1 + ratio / 100)
    if direction == "atas":
        lo, hi = sorted((threshold, true_at_flip))
        verdict = "lulus tapi tampil GAGAL" if ratio < 0 else "gagal tapi tampil LULUS"
    else:
        lo, hi = sorted((threshold, true_at_flip))
        verdict = "lulus tapi tampil GAGAL" if ratio > 0 else "gagal tapi tampil LULUS"
    return f"nilai benar {lo:,.2f}–{hi:,.2f} → {verdict} (ambang {threshold:g})"


def write_workbook(frame: pd.DataFrame, path: Path, meta: dict) -> Path:
    book = Workbook()
    sheet = book.active
    sheet.title = "Rekonsiliasi"

    sheet["A1"] = "Rekonsiliasi metode perhitungan KPI"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = (f"{meta['tech']} · grain {meta['grain']} · "
                   f"{meta['start']} … {meta['end']} · dibuat {datetime.now():%Y-%m-%d %H:%M}")
    sheet["A2"].font = NOTE_FONT

    headers = ["Metrik", "SUM(Num)/SUM(Den)", "AVG rasio per cell", "Selisih",
               "Selisih %", "Arah", "Cell-hari", "Konsekuensi pada ambang KPI"]
    for index, text in enumerate(headers, start=1):
        cell = sheet.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT

    for offset, (_, row) in enumerate(frame.iterrows(), start=5):
        values = [row["metric"], row["benar"], row["lama"], row["selisih"],
                  row["selisih_%"], row["arah"], int(row["cell_days_valid"]),
                  flip_zone(row)]
        for index, value in enumerate(values, start=1):
            if isinstance(value, float) and value != value:
                value = None
            cell = sheet.cell(offset, index, value)
            cell.font = BODY_FONT
            if index in (2, 3, 4):
                cell.number_format = "#,##0.0000"
            if index == 5:
                cell.number_format = "+0.00;-0.00"
        magnitude = abs(row["selisih_%"]) if row["selisih_%"] == row["selisih_%"] else 0
        fill = BAD_FILL if magnitude >= 5 else (WARN_FILL if magnitude >= 1 else None)
        if fill:
            for index in range(1, 9):
                sheet.cell(offset, index).fill = fill

    last = 4 + len(frame)
    note_row = last + 2
    sheet.cell(note_row, 1, "Cara membaca").font = Font(name=FONT_NAME, bold=True, size=11)
    for line in (
        "Kedua kolom dihitung dari BARIS YANG SAMA. Selisihnya murni akibat metode, "
        "bukan karena sumber datanya berbeda.",
        "SUM(Num)/SUM(Den) menimbang tiap cell sesuai besaran trafiknya. AVG rasio "
        "per cell memberi bobot sama pada cell besar dan cell kecil, sehingga cell "
        "bertrafik kecil ikut menarik angka gabungan.",
        "Makin lebar sebaran trafik antar cell, makin besar selisihnya. Karena itu "
        "metrik yang selisihnya besar bukan berarti datanya bermasalah — justru "
        "menunjukkan komposisi cell yang timpang.",
        "Kolom terakhir menerjemahkan bias itu ke vonis PASS/FAIL: pada rentang nilai "
        "sebenarnya di situ, metode lama akan memberi vonis yang keliru.",
        "Baris oranye = selisih ≥ 5%. Baris kuning = 1–5%.",
    ):
        note_row += 1
        cell = sheet.cell(note_row, 1, line)
        cell.font = NOTE_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.merge_cells(start_row=note_row, start_column=1,
                          end_row=note_row, end_column=8)
        sheet.row_dimensions[note_row].height = 26

    for index, width in enumerate([46, 18, 18, 14, 11, 26, 11, 58], start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A5"

    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)
    return path


def main() -> None:
    parser = argparse.ArgumentParser(description="Rekonsiliasi metode perhitungan KPI")
    parser.add_argument("--archive", default="./archive")
    parser.add_argument("--tech", default="4G_XL")
    parser.add_argument("--grain", default="1d")
    parser.add_argument("--start", default=None)
    parser.add_argument("--end", default=None)
    parser.add_argument("--out", default="Rekonsiliasi.xlsx")
    parser.add_argument("--top", type=int, default=15,
                        help="berapa metrik dengan selisih terbesar yang dicetak")
    args = parser.parse_args()

    frame = compare(Path(args.archive), args.tech, args.grain, args.start, args.end)
    if frame.empty:
        print("Tidak ada metrik dengan pasangan Num/Den di cakupan itu.")
        return

    ranked = frame.reindex(
        frame["selisih_%"].abs().sort_values(ascending=False).index)
    print(f"{len(frame)} metrik rasio dibandingkan.\n")
    print(f"{'Metrik':44s} {'benar':>12s} {'metode lama':>12s} {'selisih %':>10s}")
    for _, row in ranked.head(args.top).iterrows():
        ratio = row["selisih_%"]
        print(f"{row['metric'][:44]:44s} {row['benar']:12.4f} {row['lama']:12.4f} "
              f"{ratio:+10.2f}")

    big = int((ranked["selisih_%"].abs() >= 5).sum())
    mid = int(((ranked["selisih_%"].abs() >= 1) & (ranked["selisih_%"].abs() < 5)).sum())
    print(f"\nselisih >= 5%: {big} metrik | 1-5%: {mid} metrik | < 1%: "
          f"{len(frame) - big - mid} metrik")

    path = write_workbook(frame, Path(args.out), {
        "tech": args.tech, "grain": args.grain,
        "start": args.start or "(awal)", "end": args.end or "(akhir)",
    })
    print(f"\n-> {path}")


if __name__ == "__main__":
    main()
