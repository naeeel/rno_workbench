# [F1] dipindah dari arsip_kpi_pmows/ssv_prep.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
ssv_prep.py — B5: siapkan data siap tempel ke workbook SSV
===========================================================

Menyusun ulang isi arsip ke urutan kolom yang PERSIS diminta workbook SSV,
supaya bisa ditempel sekali di sel A4 tanpa menggeser apa pun.

Keputusan desain yang paling menentukan: urutan kolom TIDAK ditulis di dalam
kode. Skrip ini membaca sendiri baris kepala dari workbook SSV tujuan, lalu
mengikuti urutan itu apa adanya. Alasannya, template SSV berganti versi
(v25.b, dan seterusnya) dan urutan kolomnya bisa bergeser antar versi —
daftar yang dipatok di kode akan menempel ke posisi yang salah tanpa satu
pun pesan error.

Struktur workbook SSV yang diandalkan (terverifikasi pada v25.b):
    baris 1  header ramah        <- nama yang dirujuk sheet Refs
    baris 2  baris "Dummy"       <- penjaga SUMIFS, jangan diisi
    baris 3  header PMOWS asli   <- INI yang dipakai mencocokkan indikator
    baris 4+ area tempel

Yang TIDAK dilakukan: menghitung atau menulis skor. Aturan skoring SSV punya
changelog bertanggal; menyalinnya ke Python hanya menciptakan definisi
"lulus" kedua yang akan menyimpang diam-diam.

Pemakaian:
    python ssv_prep.py --archive ./archive --ssv "SSV_KPI_XLSMART.xlsb" \\
           --sheet "Day 4G" --start 2026-07-26 --end 2026-08-19 \\
           --out tempel_Day4G.csv
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path

import duckdb
import pandas as pd

HEADER_FRIENDLY = 0   # baris 1 di Excel
ROW_DUMMY = 1         # baris 2
HEADER_PMOWS = 2      # baris 3
FIRST_DATA_ROW = 3    # baris 4

# Sheet SSV -> (teknologi di arsip, grain, lebar area tempel).
# Lebar dipakai sebagai batas maksimum; batas sebenarnya dideteksi dari
# pengulangan nama kolom (lihat find_paste_width).
SHEETS: dict[str, tuple[str, str, int]] = {
    "Day 4G": ("4G_XL", "1d", 69),
    "BH 4G": ("4G_XL", "BH", 69),
    "Day 2G": ("2G", "1d", 15),
    "BH 2G": ("2G", "BH", 15),
}

# Kolom identitas: diisi dari dimensi arsip, bukan dari indikator.
IDENTITY_SOURCES: dict[str, str] = {
    "time": "time",
    "moentity": "entity",
    "operator": "operator",
    "msc": "site_id",      # sheet SSV menyebutnya Tower; isinya Site ID
    "tower": "site_id",
    "system": "system",
    "txrxmode": "txrx_mode",
    "vendor": "vendor",
    "band": "band",
    "cluster": "cluster",
}


def normalize(name: str) -> str:
    text = str(name).replace("\xa0", " ").replace("\ufeff", "")
    text = re.sub(r"\((%|#|dBm|dB|GB|Erl|ms|kbps|Mbps|times)\)\s*$", "", text)
    return re.sub(r"\s+", " ", text).strip()


def identity_key(name: str) -> str | None:
    """Cocokkan nama kolom identitas, apa pun awalan MO type-nya."""
    bare = re.sub(r"^\([^)]*\)\s*", "", str(name)).strip().lower()
    bare = re.sub(r"[^a-z]", "", bare)
    for key, target in IDENTITY_SOURCES.items():
        if bare == key:
            return target
    return None


def read_headers(path: Path, sheet: str) -> tuple[list[str], list[str]]:
    engine = "pyxlsb" if path.suffix.lower() == ".xlsb" else None
    frame = pd.read_excel(path, sheet_name=sheet, header=None, nrows=FIRST_DATA_ROW,
                          engine=engine)
    friendly = frame.iloc[HEADER_FRIENDLY].tolist()
    pmows = frame.iloc[HEADER_PMOWS].tolist()
    return friendly, pmows


def find_paste_width(pmows: list[str], limit: int) -> int:
    """
    Batas area tempel ditandai oleh nama kolom yang BERULANG: kolom turunan
    di sebelah kanan memuat rumus yang merujuk balik ke area tempel, sehingga
    baris kepalanya menyebut ulang nama PMOWS yang sama.
    """
    seen: set[str] = set()
    for index, name in enumerate(pmows[:limit]):
        clean = normalize(name)
        if not clean or clean in {"nan", "None", "0"}:
            continue
        if clean in seen:
            return index
        seen.add(clean)
    return min(len(pmows), limit)


def resolve_columns(friendly: list[str], pmows: list[str], width: int) -> list[dict]:
    """
    Untuk tiap kolom area tempel, tentukan dari mana isinya diambil.

    Enam kolom 4G punya baris kepala PMOWS rusak berisi angka 0 — namanya
    diambil dari baris kepala ramah. Sheet 2G juga menuliskan nama kolom 4G
    untuk Vendor dan BAND, jadi pencocokan identitas mengabaikan awalan
    MO type.
    """
    plan: list[dict] = []
    for index in range(width):
        raw = pmows[index] if index < len(pmows) else None
        text = str(raw).strip() if raw is not None else ""
        if text in {"", "0", "0.0", "nan", "None"}:
            fallback = friendly[index] if index < len(friendly) else ""
            text = str(fallback).strip()
        target = identity_key(text)
        plan.append({
            "pos": index,
            "header": text or f"col_{index}",
            "kind": "identitas" if target else "indikator",
            "source": target or normalize(text),
        })
    return plan


def fetch_wide(archive: Path, tech: str, grain: str, start, end,
               indicators: list[str]) -> pd.DataFrame:
    """Ambil arsip lalu bentangkan kembali jadi satu baris per (time, entity)."""
    connection = duckdb.connect()
    try:
        connection.execute(
            f"""
            CREATE VIEW obs AS
            SELECT * FROM read_parquet('{archive.as_posix()}/**/*.parquet',
                                       hive_partitioning = 1, union_by_name = true)
            """
        )
        long = connection.execute("""
            SELECT time, entity, indicator_name, value,
                   ANY_VALUE(operator) OVER (PARTITION BY entity)  AS operator,
                   ANY_VALUE(site_id)  OVER (PARTITION BY entity)  AS site_id,
                   ANY_VALUE(system)   OVER (PARTITION BY entity)  AS system,
                   ANY_VALUE(txrx_mode) OVER (PARTITION BY entity) AS txrx_mode,
                   ANY_VALUE(vendor)   OVER (PARTITION BY entity)  AS vendor,
                   ANY_VALUE(band)     OVER (PARTITION BY entity)  AS band,
                   ANY_VALUE(cluster)  OVER (PARTITION BY entity)  AS cluster
            FROM obs
            WHERE tech = ? AND grain = ?
              AND (? IS NULL OR date >= CAST(? AS DATE))
              AND (? IS NULL OR date <= CAST(? AS DATE))
        """, [tech, grain, start, start, end, end]).df()
    finally:
        connection.close()

    if long.empty:
        return long

    dimensions = (long[["time", "entity", "operator", "site_id", "system",
                        "txrx_mode", "vendor", "band", "cluster"]]
                  .drop_duplicates(subset=["time", "entity"]))
    wanted = set(indicators)
    values = long[long["indicator_name"].isin(wanted)]
    wide = values.pivot_table(index=["time", "entity"], columns="indicator_name",
                              values="value", aggfunc="first")
    wide.columns = [str(column) for column in wide.columns]
    return dimensions.merge(wide.reset_index(), on=["time", "entity"], how="left")


def build(archive: Path, ssv: Path, sheet: str, start, end) -> tuple:
    if sheet not in SHEETS:
        raise SystemExit(f"Sheet '{sheet}' tidak dikenali. Pilihan: {list(SHEETS)}")
    tech, grain, limit = SHEETS[sheet]

    friendly, pmows = read_headers(ssv, sheet)
    width = find_paste_width(pmows, limit)
    plan = resolve_columns(friendly, pmows, width)

    indicators = [item["source"] for item in plan if item["kind"] == "indikator"]
    wide = fetch_wide(archive, tech, grain, start, end, indicators)
    if wide.empty:
        return pd.DataFrame(), plan, [], tech, grain, width

    output = pd.DataFrame(index=wide.index)
    missing: list[str] = []
    for item in plan:
        header = item["header"]
        if item["kind"] == "identitas":
            column = item["source"]
            if column in wide.columns:
                output[header] = wide[column]
                # Kolom dikenali tapi kosong seluruhnya biasanya berarti
                # siteref belum terpasang saat ingest — beda sebabnya dari
                # kolom yang memang tidak ada di arsip.
                if wide[column].notna().sum() == 0:
                    missing.append(f"{header} (dikenali, tapi kosong di arsip)")
            else:
                output[header] = pd.NA
                missing.append(f"{header} (tidak ada di arsip)")
        else:
            name = item["source"]
            if name in wide.columns:
                output[header] = wide[name]
            else:
                output[header] = pd.NA
                missing.append(header)

    output = output.sort_values(
        [plan[0]["header"], plan[1]["header"]] if len(plan) > 1 else [plan[0]["header"]]
    ).reset_index(drop=True)
    return output, plan, missing, tech, grain, width


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Siapkan data arsip untuk ditempel ke workbook SSV")
    parser.add_argument("--archive", default="./archive")
    parser.add_argument("--ssv", required=True, help="workbook SSV tujuan (.xlsb/.xlsx)")
    parser.add_argument("--sheet", default="Day 4G", choices=list(SHEETS))
    parser.add_argument("--start", default=None)
    parser.add_argument("--end", default=None)
    parser.add_argument("--out", default=None,
                        help="berkas keluaran .csv atau .xlsx; default dari nama sheet")
    args = parser.parse_args()

    output, plan, missing, tech, grain, width = build(
        Path(args.archive), Path(args.ssv), args.sheet, args.start, args.end)

    print(f"Sheet         : {args.sheet}  ->  arsip {tech} / grain {grain}")
    print(f"Area tempel   : {width} kolom (dideteksi dari baris kepala, bukan dipatok)")
    identity = sum(1 for item in plan if item["kind"] == "identitas")
    print(f"Kolom         : {identity} identitas, {len(plan) - identity} indikator")

    if output.empty:
        print("\nTidak ada baris di arsip untuk cakupan itu.")
        print("Periksa rentang tanggal, dan pastikan grain "
              f"'{grain}' memang sudah pernah di-ingest.")
        return

    print(f"Baris         : {len(output):,}")
    if missing:
        print(f"\n{len(missing)} kolom TIDAK terisi dari arsip:")
        for header in missing:
            print(f"  ! {header}")
        print("  Kolom itu dibiarkan kosong, bukan diisi nol — supaya "
              "'tidak ada data' tidak terbaca sebagai 'nilainya nol'.")
    else:
        print("\nSemua kolom area tempel terisi dari arsip.")

    target = Path(args.out) if args.out else Path(
        f"tempel_{args.sheet.replace(' ', '')}.csv")
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.suffix.lower() == ".xlsx":
        output.to_excel(target, index=False)
    else:
        output.to_csv(target, index=False)
    print(f"\n-> {target}")
    print(f"Tempel mulai sel A{FIRST_DATA_ROW + 1} di sheet '{args.sheet}'. "
          f"Jangan hapus baris Dummy di baris {ROW_DUMMY + 1}.")
    print("Skrip ini tidak menghitung dan tidak menulis skor apa pun.")


if __name__ == "__main__":
    main()
