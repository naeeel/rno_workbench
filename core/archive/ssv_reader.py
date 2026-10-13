# [F1] dipindah dari arsip_kpi_pmows/ssv_reader.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
ssv_reader.py — Lapis 1b: baca workbook SSV sebagai sumber CADANGAN
====================================================================

Kenapa ada: kalau tarikan PMOWS gagal atau data historisnya sudah lewat
retensi, workbook SSV yang beredar masih memuat data Day dan BH yang sama.
Skrip ini mengambilnya dan memasukkannya ke arsip yang sama dengan
pmows_ingest.py, ditandai `source='ssv'` supaya asalnya selalu bisa dilacak.

PRIORITAS TIDAK BERUBAH: PMOWS tetap sumber utama. SSV dipakai hanya untuk
menambal tanggal yang tidak ada di arsip. Kalau tanggal itu sudah ada dari
PMOWS, baris SSV DILEWATI kecuali dipaksa dengan --prefer-ssv. Alasannya:
SSV adalah salinan tangan kedua yang ditempel manusia, dan ketergantungan
pada kiriman SSV justru yang sedang dikurangi.

Yang TIDAK dilakukan skrip ini:
  * tidak membaca sheet skoring (PassFail, Weighted KPI Score, Achievement)
  * tidak menghitung ulang skor apa pun
Aturan skoring SSV punya changelog bertanggal dan berubah dari waktu ke
waktu; menyalinnya ke Python hanya menciptakan definisi "lulus" kedua yang
akan menyimpang diam-diam.

Pemakaian:
    python ssv_reader.py SSV_KPI_XLSMART_*.xlsb --archive ./archive \\
           --catalog ./indicator_catalog.parquet
    python ssv_reader.py <file> --archive ./archive --dry-run
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd

from core.archive.ingest import (
    append_ledger,
    enrich_siteref,
    resolve_site,
    file_fingerprint,
    map_columns,
    to_long,
    write_partitions,
)

# ---------------------------------------------------------------------------
# Struktur workbook SSV (terverifikasi pada SSV_KPI_XLSMART_Upd_v25_b_*)
# ---------------------------------------------------------------------------
#
#   baris 0 : header ramah      <- nama yang dirujuk sheet Refs dan rumus
#   baris 1 : baris "Dummy"     <- sengaja ada agar SUMIFS tak kena tabel
#                                  kosong; JANGAN dianggap data
#   baris 2 : header PMOWS asli <- INI yang dipakai mencocokkan indikator
#   baris 3+: data tempelan
#
HEADER_FRIENDLY = 0
ROW_DUMMY = 1
HEADER_PMOWS = 2
FIRST_DATA_ROW = 3   # dugaan lama; kini hanya dipakai sebagai cadangan


def find_header_row(raw, catalog, tech: str, limit: int = 6) -> int:
    """
    Cari baris kepala dengan MENCOBA mencocokkan, bukan menebak posisinya.

    Dugaan lama (kepala ramah di baris 1, "Dummy" di baris 2, kepala PMOWS di
    baris 3) ternyata SALAH untuk workbook SSV v25.b yang sebenarnya: kepalanya
    hanya SATU baris di baris 1, dan baris 2 adalah baris Dummy yang berisi
    data. Karena versi template bisa berubah lagi, posisinya dideteksi
    daripada dipatok.

    Baris yang dipilih adalah yang paling banyak kolomnya dikenali katalog.
    """
    best_row, best_score = 0, -1
    for index in range(min(limit, len(raw))):
        names = [str(v).strip() if v is not None else ""
                 for v in raw.iloc[index].tolist()]
        if not any(names):
            continue
        _dims, indicators, _unmatched = map_columns(names, catalog, tech)
        score = len(indicators)
        if score > best_score:
            best_row, best_score = index, score
    return best_row

# Sheet masukan -> (teknologi, granularitas, jumlah kolom area tempel).
# Kolom di luar batas ini berisi rumus turunan, bukan data tempelan.
SHEETS: dict[str, tuple[str, str, int]] = {
    "Day 4G": ("4G_XL", "1d", 69),
    "BH 4G": ("4G_XL", "BH", 69),
    "Day 2G": ("2G", "1d", 15),
    "BH 2G": ("2G", "BH", 15),
}


#: Mesin pembaca .xlsb, diurutkan dari yang tercepat. calamine ditulis dalam
#: Rust; pada workbook SSV nyata (63 MB, 4 sheet) ia selesai dalam 8,6 detik
#: sementara pyxlsb butuh 40,3 detik — sekitar 5x. pyxlsb tetap disimpan
#: sebagai cadangan karena calamine belum tentu terpasang di tiap komputer.
ENGINES = ("calamine", "pyxlsb")


def read_sheet(path: Path, sheet: str) -> pd.DataFrame | None:
    if path.suffix.lower() != ".xlsb":
        try:
            return pd.read_excel(path, sheet_name=sheet, header=None)
        except ValueError:
            return None  # sheet tidak ada di workbook ini

    terakhir = None
    for engine in ENGINES:
        try:
            return pd.read_excel(path, sheet_name=sheet, header=None,
                                 engine=engine)
        except ValueError:
            return None  # sheet tidak ada di workbook ini
        except ImportError:
            continue     # mesinnya belum terpasang, coba berikutnya
        except Exception as error:
            terakhir = error
            continue
    raise RuntimeError(
        "tidak ada mesin pembaca .xlsb yang berhasil. Pasang salah satunya: "
        "pip install python-calamine (cepat), atau pip install pyxlsb"
        + (f" — kesalahan terakhir: {terakhir}" if terakhir else ""))


def resolve_headers(raw: pd.DataFrame, width: int) -> list[str]:
    """
    Susun nama kolom dari baris 2 (header PMOWS), dengan dua tambalan yang
    sudah diketahui ada di template:

    1. Enam kolom 4G (DL/UL Packet Loss PDCP, Packet Latency) punya baris 2
       rusak berisi angka 0 — namanya harus diambil dari baris 0.
    2. Sheet 2G meminta nama kolom 4G untuk Vendor dan BAND: baris 2 tertulis
       (4G Cell FDD)Vendor / (4G Cell FDD)BAND padahal baris 0 benar
       (2G Cell)Vendor / (2G Cell)BAND. Tempelnya per posisi jadi datanya
       benar; yang salah hanya labelnya.
    """
    pmows = raw.iloc[HEADER_PMOWS, :width].tolist()
    friendly = raw.iloc[HEADER_FRIENDLY, :width].tolist()

    names: list[str] = []
    for index, (label, fallback) in enumerate(zip(pmows, friendly)):
        text = str(label).strip() if label is not None else ""
        broken = text in {"", "0", "0.0", "nan", "None"}
        if broken:
            text = str(fallback).strip()
        names.append(text or f"col_{index}")
    return names


def strip_dummy_and_blanks(frame: pd.DataFrame, time_column: str) -> pd.DataFrame:
    """Buang baris Dummy dan baris kosong di ekor area tempel."""
    if time_column not in frame.columns:
        return frame.iloc[0:0]
    times = pd.to_datetime(frame[time_column], errors="coerce")
    return frame.loc[times.notna()].copy()


def existing_dates(archive: Path, tech: str, grain: str) -> set[str]:
    """Tanggal yang sudah ada di arsip dari sumber PMOWS."""
    import duckdb

    pattern = (archive / f"tech={tech}" / f"grain={grain}").as_posix()
    try:
        rows = duckdb.sql(
            f"""
            SELECT DISTINCT date FROM read_parquet('{pattern}/**/*.parquet',
                                                   hive_partitioning = 1)
            WHERE source <> 'ssv'
            """
        ).fetchall()
    except Exception:
        return set()
    return {str(row[0]) for row in rows}


def process_sheet(
    path: Path, sheet: str, tech: str, grain: str, width: int,
    catalog: pd.DataFrame, archive: Path, siteref: Path | None,
    batch_id: str, prefer_ssv: bool, dry_run: bool,
) -> int:
    raw = read_sheet(path, sheet)
    if raw is None or len(raw) <= FIRST_DATA_ROW:
        print(f"  [{sheet}] tidak ada / kosong")
        return 0

    header_row = find_header_row(raw, catalog, tech)
    names = [str(v).strip() if v is not None else f"col_{i}"
             for i, v in enumerate(raw.iloc[header_row].tolist()[:width])]
    frame = raw.iloc[header_row + 1:, :width].copy()
    frame.columns = names
    if header_row != FIRST_DATA_ROW - 1:
        print(f"  [{sheet}] baris kepala terdeteksi di baris {header_row + 1}")

    dimensions, indicators, unmatched = map_columns(names, catalog, tech)
    if not indicators:
        print(f"  [{sheet}] tidak ada kolom indikator yang dikenali — dilewati")
        return 0

    frame = frame.rename(columns=dimensions)
    if "time" not in frame.columns and "date_part" in frame.columns:
        # Workbook SSV menamai kolom waktunya "Date", bukan "Time". Pemetaan
        # dimensi mengubahnya jadi `date_part` (kolom tanggal terpisah yang
        # biasanya dipasangkan dengan `hour_part`); di sini tidak ada kolom
        # jam, jadi date_part itu sendiri yang jadi sumbu waktu.
        frame = frame.rename(columns={"date_part": "time"})
    if "time" not in frame.columns:
        print(f"  [{sheet}] kolom waktu tidak ditemukan — dilewati")
        return 0

    frame = strip_dummy_and_blanks(frame, "time")
    # .xlsb menyimpan tanggal sebagai angka seri Excel, bukan teks tanggal.
    # Titik nolnya 1899-12-30 (bukan 1900-01-01) karena Excel memperlakukan
    # 1900 sebagai tahun kabisat.
    serial = pd.to_numeric(frame["time"], errors="coerce")
    if serial.notna().mean() > 0.5:
        frame["time"] = pd.Timestamp("1899-12-30") + pd.to_timedelta(
            serial, unit="D")
    else:
        frame["time"] = pd.to_datetime(frame["time"], errors="coerce")
    frame = frame[frame["time"].notna()]
    if frame.empty:
        print(f"  [{sheet}] tidak ada baris data (hanya Dummy) — dilewati")
        return 0

    print(f"  [{sheet}] tech={tech} grain={grain}  {len(frame):,} baris, "
          f"{len(indicators)} indikator, {len(unmatched)} kolom diabaikan")

    if not prefer_ssv:
        taken = existing_dates(archive, tech, grain)
        before = len(frame)
        frame = frame[~frame["time"].dt.date.astype(str).isin(taken)]
        skipped = before - len(frame)
        if skipped:
            print(f"       {skipped:,} baris dilewati — tanggalnya sudah ada dari PMOWS")
        if frame.empty:
            return 0

    long = to_long(frame, indicators, catalog, tech, grain)
    long["source"] = "ssv"
    long["batch_id"] = batch_id
    long["ingested_at"] = pd.Timestamp.now(tz="UTC")
    long = enrich_siteref(long, siteref)
    long = resolve_site(long)

    if dry_run:
        print(f"       [DRY-RUN] {len(long):,} baris long tidak ditulis")
        return len(long)

    for item in write_partitions(long, archive):
        print(f"       [TULIS] {item}")
    return len(long)


def main() -> None:
    parser = argparse.ArgumentParser(description="Baca workbook SSV ke arsip")
    parser.add_argument("files", nargs="+")
    parser.add_argument("--archive", default="./archive")
    parser.add_argument("--catalog", default="./indicator_catalog.parquet")
    parser.add_argument("--siteref", default=None)
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument(
        "--prefer-ssv", action="store_true",
        help="timpa tanggal yang sudah ada dari PMOWS (default: PMOWS menang)",
    )
    args = parser.parse_args()

    archive = Path(args.archive)
    archive.mkdir(parents=True, exist_ok=True)
    catalog = pd.read_parquet(args.catalog)
    siteref = Path(args.siteref) if args.siteref else None

    total = 0
    for name in args.files:
        path = Path(name)
        print(f"\n=== {path.name}")
        fingerprint = file_fingerprint(path)
        batch_id = f"ssv-{pd.Timestamp.now(tz="UTC"):%Y%m%dT%H%M%S}-{fingerprint[:6]}"

        rows = 0
        for sheet, (tech, grain, width) in SHEETS.items():
            rows += process_sheet(
                path, sheet, tech, grain, width, catalog, archive, siteref,
                batch_id, args.prefer_ssv, args.dry_run,
            )
        total += rows

        if not args.dry_run:
            append_ledger(archive, {
                "file": path.name, "fingerprint": fingerprint,
                "status": "ok" if rows else "empty", "source": "ssv",
                "batch_id": batch_id, "rows": rows,
                "ingested_at": pd.Timestamp.now(tz="UTC"),
            })

    print(f"\nTotal {total:,} baris dari SSV.")
    sys.exit(0)


if __name__ == "__main__":
    main()
