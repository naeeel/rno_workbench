#!/usr/bin/env python3
"""
ssh_draft.py — susun draf sheet "4G KPI" laporan SSH dari arsip
================================================================

Tujuannya BUKAN menghasilkan laporan jadi. Tujuannya memangkas pekerjaan:
mengisi angka Before/After per sektor, mengusulkan vonis, dan menandai
dengan jelas mana yang belum bisa diisi — supaya penyusun laporan tinggal
memeriksa dan memutuskan, bukan menghitung ulang dari nol.

Tiga hal yang sengaja TIDAK dipatok di kode:

1. Daftar KPI, ambang, dan level evaluasi dibaca dari LAPORAN CONTOH yang
   diberikan, bukan ditulis di sini. Laporan berganti versi dan barisnya
   bisa bertambah; daftar yang dipatok akan diam-diam ketinggalan.
2. Pemetaan KPI ke kolom PMOWS dibaca dari `kpi_mapping_4g.csv` yang bisa
   disunting tanpa menyentuh kode. Baris yang kolomnya kosong dilaporkan
   sebagai "belum dipetakan", bukan dilewati diam-diam.
3. Vonis yang dihasilkan berstatus USULAN. Pada laporan 12JKU0044, 33 dari
   199 sel vonisnya tidak mengikuti ambang yang tertulis di laporan itu
   sendiri — sebagian memang keputusan manusia. Draf ini menyediakan kolom
   Override dan Alasan, bukan memaksa angkanya cocok.

Pemakaian:
    python ssh_draft.py --archive ./archive --contoh laporan_lama.xlsx \\
           --before 2026-01-01:2026-01-07 --after 2026-01-09:2026-01-15 \\
           --site JAW-JK-CKG-0450 --out Draf_4G_KPI.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
from datetime import datetime
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import ssh_rules as rules

import theme as T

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

CATEGORIES = {"accessibility", "retainability", "mobility", "quality", "integrity"}

# Ambang Improve dibandingkan pada AGREGAT sektor, bukan per cell. Diuji pada
# 12JKU0044: memakai agregat memperbaiki 8 dari 19 ketidakcocokan, karena
# sektor yang dipecah beam otomatis terlihat memburuk kalau dinilai per beam.
IMPROVE_ON_SECTOR = True


def read_layout(path: Path, sheet: str = "4G KPI") -> list[dict]:
    """
    Ambil kerangka KPI dari PROFIL (.csv) atau langsung dari laporan (.xlsx).

    Profil lebih disukai: laporan SSH berukuran ratusan MB dan membukanya
    memakan waktu lama padahal yang diambil cuma 34 baris. Profil dibuat
    sekali lewat ssh_profile.py, lalu dipakai berulang — dan ambangnya bisa
    disunting di sana tanpa menyentuh kode.
    """
    if path.suffix.lower() == ".csv":
        import ssh_profile

        layout: list[dict] = []
        for entry in ssh_profile.read_profile(path):
            if entry["jenis"] == "kategori":
                layout.append({"kategori": entry["kpi"]})
                continue
            layout.append({
                "kpi": entry["kpi"],
                "level": entry["level"] or "Sector",
                "ambang_teks": entry["ambang"],
                "ambang": rules.parse_threshold(entry["ambang"]),
            })
        return layout
    return _read_layout_from_report(path, sheet)


def _read_layout_from_report(path: Path, sheet: str = "4G KPI") -> list[dict]:
    """
    Ambil daftar KPI, level evaluasi, dan ambang dari laporan contoh.

    Baris kategori (Accessibility, Quality, dst) dikenali dari kolom ambang
    yang kosong — bukan dari daftar nama yang dipatok, supaya kategori baru
    ikut terbaca.
    """
    book = load_workbook(path, read_only=True, data_only=True)
    sheet_obj = book[sheet]
    rows = list(sheet_obj.iter_rows(min_row=1, max_row=60, max_col=4,
                                    values_only=True))
    layout: list[dict] = []
    for row in rows[3:]:
        name = (str(row[1]).strip() if row[1] else "")
        if not name:
            continue
        level = (str(row[2]).strip() if row[2] else "")
        threshold = row[3]
        if not level and not threshold:
            if name.lower() in CATEGORIES or len(name.split()) <= 2:
                layout.append({"kategori": name})
            continue
        layout.append({
            "kpi": name,
            "level": "Site" if level.lower().startswith("site") else "Sector",
            "ambang_teks": threshold,
            "ambang": rules.parse_threshold(threshold),
        })
    book.close()
    return layout


def read_mapping(path: Path) -> dict[str, dict]:
    mapping = {}
    with path.open(encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            mapping[row["kpi_laporan"].strip()] = {
                "num": (row.get("num") or "").strip(),
                "den": (row.get("den") or "").strip(),
                "skala": float(row.get("skala") or 1),
                "catatan": (row.get("catatan") or "").strip(),
            }
    return mapping


def fetch(archive: Path, tech: str, grain: str, window: tuple[str, str],
          site: str | None) -> pd.DataFrame:
    """Ambil arsip per (entity, indicator_name) untuk satu jendela waktu."""
    connection = duckdb.connect()
    try:
        connection.execute(
            f"""
            CREATE VIEW obs AS
            SELECT * FROM read_parquet('{archive.as_posix()}/**/*.parquet',
                                       hive_partitioning = 1, union_by_name = true)
            """
        )
        clause = "AND site_id ILIKE '%' || ? || '%'" if site else ""
        params = [tech, grain, window[0], window[1]] + ([site] if site else [])
        return connection.execute(f"""
            SELECT entity, indicator_name, SUM(value) AS total
            FROM obs
            WHERE tech = ? AND grain = ?
              AND date >= CAST(? AS DATE) AND date <= CAST(? AS DATE)
              {clause}
            GROUP BY entity, indicator_name
        """, params).df()
    finally:
        connection.close()


def by_sector(frame: pd.DataFrame, num: str, den: str, scale: float) -> dict:
    """
    Hitung nilai per sektor. Sektor diambil dari digit terakhir Cell ID —
    pola yang sama dipakai sheet Source workbook CCH untuk memisahkan CID.

    Mengembalikan {nomor sektor: nilai} plus kunci 'SITE' untuk agregat
    seluruh site, karena sebagian KPI dievaluasi di level site.
    """
    if frame.empty or not num:
        return {}
    wanted = {num} | ({den} if den else set())
    subset = frame[frame["indicator_name"].isin(wanted)].copy()
    if subset.empty:
        return {}
    subset["sektor"] = subset["entity"].map(rules.sector_of)

    result: dict = {}
    groups = list(subset.groupby("sektor")) + [("SITE", subset)]
    for key, group in groups:
        numerator = group.loc[group["indicator_name"] == num, "total"].sum()
        if den:
            denominator = group.loc[group["indicator_name"] == den, "total"].sum()
            value = (numerator / denominator * scale) if denominator else None
        else:
            value = numerator          # KPI jadi: dijumlahkan apa adanya
        if value is not None and value == value:
            result[key] = float(value)
    return result


def build(archive: Path, sample: Path, mapping_path: Path, before: tuple,
          after: tuple, site: str | None, tech: str, grain: str,
          should_cancel=None) -> tuple:
    layout = read_layout(sample)
    mapping = read_mapping(mapping_path)

    before_frame = fetch(archive, tech, grain, before, site)
    after_frame = fetch(archive, tech, grain, after, site)

    sectors = sorted(
        {s for s in before_frame["entity"].map(rules.sector_of).dropna()} |
        {s for s in after_frame["entity"].map(rules.sector_of).dropna()}
    ) if not (before_frame.empty and after_frame.empty) else []

    baris = []
    belum_dipetakan = []
    for item in layout:
        # Diperiksa di sela KPI: tiap KPI adalah beberapa agregasi terpisah,
        # jadi ini titik henti yang wajar tanpa meninggalkan hasil separuh.
        if should_cancel is not None and should_cancel():
            print("[DIBATALKAN] sisa KPI tidak diproses.")
            break
        if "kategori" in item:
            baris.append({"kategori": item["kategori"]})
            continue

        name = item["kpi"]
        info = mapping.get(name)
        if not info or not info["num"]:
            belum_dipetakan.append(name)
            baris.append({
                "kpi": name, "level": item["level"],
                "ambang_teks": item["ambang_teks"], "ambang": item["ambang"],
                "belum": True,
                "catatan": (info or {}).get("catatan", "belum ada di tabel pemetaan"),
            })
            continue

        b_values = by_sector(before_frame, info["num"], info["den"], info["skala"])
        a_values = by_sector(after_frame, info["num"], info["den"], info["skala"])
        catatan = info["catatan"]
        if not b_values and not a_values:
            # Dipetakan, tapi kolomnya memang tidak ada di arsip — beda
            # sebabnya dari "belum dipetakan", dan tindak lanjutnya juga beda.
            catatan = (f"kolom '{info['num']}' tidak ada di arsip untuk cakupan ini"
                       + (f" — {catatan}" if catatan else ""))
        baris.append({
            "kpi": name, "level": item["level"],
            "ambang_teks": item["ambang_teks"], "ambang": item["ambang"],
            "before": b_values, "after": a_values, "belum": False,
            "catatan": catatan,
        })

    return baris, sectors, belum_dipetakan


def write(baris: list, sectors: list, belum: list, out: Path, meta: dict) -> Path:
    book = Workbook()
    sheet = book.active
    sheet.title = "Draf 4G KPI"

    sheet["A1"] = "DRAF — bukan laporan final"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = (f"{meta['site'] or 'semua site'} · Before {meta['before'][0]}..{meta['before'][1]}"
                   f" · After {meta['after'][0]}..{meta['after'][1]}"
                   f" · dibuat {datetime.now():%Y-%m-%d %H:%M}")
    sheet["A2"].font = NOTE_FONT
    sheet["A3"] = ("Kolom Vonis berisi USULAN dari ambang tertulis. Pada laporan "
                   "contoh, 33 dari 199 sel tidak mengikuti ambangnya sendiri — "
                   "sebagian memang keputusan manusia. Pakai kolom Override bila perlu.")
    sheet["A3"].font = Font(name=FONT_NAME, italic=True, size=9, color="C00000")

    label = [f"S{int(s)}" for s in sectors]
    head = (["KPI", "Level", "Ambang"]
            + [f"Before {x}" for x in label]
            + [f"After {x}" for x in label]
            + [f"Vonis {x}" for x in label]
            + ["Override", "Alasan override", "Catatan pemetaan"])
    start = 5
    for index, text in enumerate(head, start=1):
        cell = sheet.cell(start, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="bottom")

    row = start + 1
    counts = {rules.PASS: 0, rules.NOT_PASS: 0, rules.INFO: 0, "belum": 0}
    for item in baris:
        if "kategori" in item:
            cell = sheet.cell(row, 1, item["kategori"])
            cell.font = Font(name=FONT_NAME, bold=True, size=10)
            for column in range(1, len(head) + 1):
                sheet.cell(row, column).fill = CAT_FILL
            row += 1
            continue

        sheet.cell(row, 1, item["kpi"]).font = BODY_FONT
        sheet.cell(row, 2, item["level"]).font = BODY_FONT
        sheet.cell(row, 3, item["ambang_teks"]).font = BODY_FONT

        if item["belum"]:
            counts["belum"] += 1
            cell = sheet.cell(row, 4, "BELUM DIPETAKAN")
            cell.font = BODY_FONT
            for column in range(1, len(head) + 1):
                sheet.cell(row, column).fill = WARN_FILL
            sheet.cell(row, len(head), item["catatan"]).font = NOTE_FONT
            row += 1
            continue

        site_level = item["level"] == "Site"
        for offset, sector in enumerate(sectors):
            key = "SITE" if site_level else sector
            value = item["before"].get(key)
            cell = sheet.cell(row, 4 + offset, value)
            cell.font = BODY_FONT
            cell.number_format = "#,##0.0000"
        for offset, sector in enumerate(sectors):
            key = "SITE" if site_level else sector
            value = item["after"].get(key)
            cell = sheet.cell(row, 4 + len(sectors) + offset, value)
            cell.font = BODY_FONT
            cell.number_format = "#,##0.0000"

        for offset, sector in enumerate(sectors):
            key = "SITE" if site_level else sector
            before_value = item["before"].get(key)
            after_value = item["after"].get(key)
            hasil = rules.verdict(item["ambang"], before_value, after_value,
                                  item["kpi"])
            column = 4 + 2 * len(sectors) + offset
            cell = sheet.cell(row, column, hasil)
            cell.font = BODY_FONT
            if hasil == rules.PASS:
                cell.fill = GOOD_FILL
                counts[rules.PASS] += 1
            elif hasil == rules.NOT_PASS:
                cell.fill = BAD_FILL
                counts[rules.NOT_PASS] += 1
            else:
                cell.fill = INFO_FILL
                counts[rules.INFO] = counts.get(rules.INFO, 0) + 1

        sheet.cell(row, len(head), item["catatan"]).font = NOTE_FONT
        row += 1

    widths = ([40, 9, 13] + [13] * (3 * len(sectors)) + [12, 26, 46])
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = sheet.cell(start + 1, 4)

    # Sheet kedua: apa yang belum bisa diisi, supaya tidak tersembunyi
    todo = book.create_sheet("Belum bisa diisi")
    todo["A1"] = "KPI yang belum bisa dihitung"
    todo["A1"].font = TITLE_FONT
    todo["A2"] = ("Bukan berarti datanya tidak ada — berarti pemetaan ke kolom "
                  "PMOWS belum diketahui. Lengkapi di kpi_mapping_4g.csv, "
                  "lalu jalankan ulang.")
    todo["A2"].font = NOTE_FONT
    for index, text in enumerate(["KPI", "Catatan"], start=1):
        cell = todo.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for offset, item in enumerate(
            [b for b in baris if b.get("belum")], start=5):
        todo.cell(offset, 1, item["kpi"]).font = BODY_FONT
        cell = todo.cell(offset, 2, item["catatan"])
        cell.font = BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        for column in (1, 2):
            todo.cell(offset, column).fill = WARN_FILL
    todo.column_dimensions["A"].width = 40
    todo.column_dimensions["B"].width = 80

    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out, counts


def parse_window(text: str) -> tuple[str, str]:
    parts = text.split(":")
    if len(parts) != 2:
        raise SystemExit(f"Rentang harus AWAL:AKHIR, bukan '{text}'")
    return parts[0].strip(), parts[1].strip()


def main() -> None:
    here = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="Susun draf sheet 4G KPI laporan SSH")
    parser.add_argument("--archive", required=True)
    parser.add_argument("--contoh", required=True, metavar="PROFIL_ATAU_LAPORAN",
                        help="profil .csv (disarankan) atau laporan SSH .xlsx")
    parser.add_argument("--mapping", default=str(here / "kpi_mapping_4g.csv"))
    parser.add_argument("--before", required=True, metavar="AWAL:AKHIR")
    parser.add_argument("--after", required=True, metavar="AWAL:AKHIR")
    parser.add_argument("--site", default=None)
    parser.add_argument("--tech", default="4G_XL")
    parser.add_argument("--grain", default="1d")
    parser.add_argument("--out", default="Draf_4G_KPI.xlsx")
    args = parser.parse_args()

    before = parse_window(args.before)
    after = parse_window(args.after)

    baris, sectors, belum = build(
        Path(args.archive), Path(args.contoh), Path(args.mapping),
        before, after, args.site, args.tech, args.grain)

    if not sectors:
        print("Tidak ada data di arsip untuk cakupan itu.")
        print("Periksa rentang tanggal, filter site, dan grain.")
        return

    path, counts = write(baris, sectors, belum, Path(args.out), {
        "site": args.site, "before": before, "after": after})

    total_kpi = sum(1 for b in baris if "kategori" not in b)
    kosong = sum(1 for b in baris if "kategori" not in b and not b.get("belum")
                 and not b.get("before") and not b.get("after"))
    print(f"Sektor terdeteksi : {sectors}")
    print(f"Baris KPI         : {total_kpi}")
    print(f"  terisi          : {total_kpi - counts['belum']}")
    print(f"  belum dipetakan : {counts['belum']}")
    print(f"  dipetakan tapi kolomnya tidak ada di arsip : {kosong}")
    print(f"Vonis usulan      : {counts[rules.PASS]} PASS, "
          f"{counts[rules.NOT_PASS]} NOT PASS, {counts.get(rules.INFO, 0)} lainnya")
    print(f"\n-> {path}")
    print("Vonis di draf ini USULAN. Periksa, lalu pakai kolom Override bila "
          "keputusannya berbeda.")


if __name__ == "__main__":
    main()
