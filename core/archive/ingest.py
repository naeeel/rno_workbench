# [F1] dipindah dari ssh_app/pmows_ingest.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
pmows_ingest.py — Lapis 1: ingest harian
========================================

Alur: baca file tarikan -> validasi -> normalisasi ke bentuk long ->
tulis Parquet per (tech, date) -> catat di ledger.

Sifat penting:
  * IDEMPOTEN. Partisi satu tanggal ditulis utuh sebagai satu unit
    (bukan append), jadi rerun hari yang sama tidak menggandakan data.
  * GAGAL DI DEPAN. Kalau validasi tidak lolos, tidak ada yang ditulis.
  * TIDAK MENEBAK. Kolom yang tidak cocok dengan katalog dilaporkan,
    bukan didiam-diamkan.

Pemakaian:
    python pmows_ingest.py <file...> --archive ./archive --catalog ./indicator_catalog.parquet
    python pmows_ingest.py ./inbox/*.csv --archive ./archive --dry-run
"""

from __future__ import annotations

import argparse
import hashlib
import json
import gc
import re
import shutil
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path

import duckdb
import pandas as pd

# ---------------------------------------------------------------------------
# Konfigurasi
# ---------------------------------------------------------------------------

# Kolom dimensi yang dikenali. Kunci = pola nama di file tarikan (case-insensitive),
# nilai = nama baku di arsip. Tambahkan varian baru di sini, jangan di kode.
# Urutan diperiksa dari atas; pola pertama yang cocok menang.
# 'Time' harus diperiksa SEBELUM 'Date' karena output Tab 1 (Process CSV)
# memuat Date, Hour, DAN Time sekaligus — Time adalah timestamp penuh,
# Date/Hour adalah pecahannya. Tanpa urutan ini keduanya di-rename jadi
# 'time' dan menghasilkan kolom duplikat.
DIMENSION_PATTERNS: dict[str, str] = {
    r"^time$|^datetime$|^start ?time$": "time",
    r"^date$": "date_part",
    r"^hour$": "hour_part",
    r"moentity|^cell ?name$|^object$": "entity",
    r"operator": "operator",
    r"vendor": "vendor",
    r"\bband\b": "band",
    r"txrxmode": "txrx_mode",
    r"\bsystem\b": "system",
    r"\bmsc\b": "msc",
    # Sheet 2G di workbook SSV memakai "TowerID", bukan "MSC" — isinya sama
    # (kode site). Tanpa pola ini, seluruh cell 2G dari SSV masuk arsip tanpa
    # site_id padahal kolomnya ada di berkas.
    r"^tower ?id$|^tower$": "msc",
    # Template SSH 5G resmi memuat kolom Cluster langsung dari PMOWS, dan
    # sebagian tarikan lain juga. Tanpa pola ini kolomnya tidak dikenali dan
    # cluster selalu harus datang dari siteref.
    r"^cluster$|^cluster ?name$|^new ?cluster ?name$": "cluster",
}

# Nama kolom yang dipakai template tarikan tapi TIDAK ada persis di katalog.
# Pemetaan ditulis eksplisit di sini, bukan ditebak dengan pencocokan samar —
# tebakan yang salah akan menaruh angka di indikator yang keliru tanpa jejak.
# Setiap pemakaian alias dicatat di log ingest.
COLUMN_ALIASES: dict[str, str] = {
    "4G_Cell_Downlink User Throughput_Num": "4G_Downlink User Throughput_Num",
    "4G_Cell_Downlink User Throughput_Den": "4G_Downlink User Throughput_Den",
    "4G_Cell_Downlink User Throughput_Denom": "4G_Downlink User Throughput_Den",
}

# Teknologi ditebak dari nama file. Urutan penting: SF diperiksa sebelum XL.
TECH_FROM_FILENAME: list[tuple[str, str]] = [
    (r"2G", "2G"),
    (r"4G[_ -]?SF|SF[_ -]?4G", "4G_SF"),
    (r"4G", "4G_XL"),
    (r"5G", "5G"),
]

# Kunci unik satu observasi. Dedup dan deteksi duplikat memakai ini.
GRAIN_KEYS = ["time", "tech", "grain", "entity", "indicator_code"]

# Granularitas baris. Dipisah di partisi supaya query tidak menghitung ganda:
#   1H  tarikan hourly   -> 24 baris per cell per hari
#   1d  tarikan daily    -> 1 baris per cell per hari, jam selalu 0
#   BH  tarikan busy hour-> 1 baris per cell per hari, jam BERMAKNA (0-23)
GRAINS = ("1H", "1d", "BH")

# Ambang validasi.
MIN_HOURS_PER_DAY = 24  # tarikan hourly harian harus penuh
MAX_UNMATCHED_RATIO = 0.20  # >20% kolom tak dikenali dianggap format asing


class ValidationError(Exception):
    """Dilempar kalau file tidak lolos validasi. Tidak ada yang ditulis."""


# ---------------------------------------------------------------------------
# Utilitas
# ---------------------------------------------------------------------------


def normalize_indicator_name(raw: str) -> str:
    """
    Samakan nama indikator antar tools.

    Perbedaan penamaan yang sudah terbukti ada di lapangan:
      '4G_NAV_KPI(%)'          -> '4G_NAV_KPI'
      '4G_UL RSSI_Denom(dBm)'  -> '4G_UL RSSI_Denom'
      NBSP dan spasi ganda     -> spasi tunggal
    """
    text = str(raw).replace("\xa0", " ")
    text = re.sub(r"\((%|#|dBm|dB|GB|Erl|ms|kbps|Mbps|times)\)\s*$", "", text, flags=re.I)
    return re.sub(r"\s+", " ", text).strip()


def file_fingerprint(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()[:16]


def looks_like_ssv(path: Path) -> bool:
    """
    Workbook SSV dikenali dari namanya dulu (murah), baru dari nama sheet di
    dalamnya. Membuka .xlsb besar hanya untuk mengecek nama sheet itu lambat.
    """
    if "ssv" in path.name.lower():
        return True
    if path.suffix.lower() not in {".xlsb", ".xlsx", ".xlsm"}:
        return False
    try:
        engine = "pyxlsb" if path.suffix.lower() == ".xlsb" else None
        with pd.ExcelFile(path, engine=engine) as book:
            return any(name in book.sheet_names
                       for name in ("Day 4G", "BH 4G", "Day 2G", "BH 2G"))
    except Exception:
        return False


def detect_tech_file(path: Path) -> str | None:
    """[F2, temuan F1 #1] Teknologi dari ISI berkas (core.inbox), bukan nama.
    '20261002_4G_Hourly_SF.csv' dulu terbaca 4G_XL lalu ditolak (69% kolom asing).
    Jatuh ke pola nama hanya bila isi tidak bisa dibaca (mis. parquet)."""
    try:
        from core.inbox import detect
        d = detect(path)
        if d.tech in ("4G_XL", "4G_SF", "2G", "5G"):
            return d.tech
    except Exception:  # noqa: BLE001 — bukan CSV PMOWS: pakai cara lama
        pass
    return detect_tech(path.name)


def detect_tech(filename: str) -> str | None:
    for pattern, tech in TECH_FROM_FILENAME:
        if re.search(pattern, filename, flags=re.I):
            return tech
    return None


def detect_grain(frame: pd.DataFrame) -> tuple[str, str]:
    """
    Tebak granularitas dari bentuk data. Kembalikan (grain, alasan).

    Pembeda daily vs busy hour BUKAN jumlah barisnya — dua-duanya satu baris
    per cell per hari. Pembedanya kolom jam: daily selalu 0, busy hour
    tersebar 0-23 karena jamnya adalah jam tersibuk cell itu.
    """
    per_cell_day = frame.groupby([frame["time"].dt.date, "entity"]).size()
    typical = per_cell_day.median() if len(per_cell_day) else 0
    hours = frame["time"].dt.hour

    if typical > 1:
        return "1H", f"{typical:.0f} baris per cell per hari"
    if hours.nunique() <= 1:
        return "1d", "1 baris per cell per hari, jam seragam"
    return "BH", f"1 baris per cell per hari, jam tersebar ({hours.nunique()} nilai)"


def read_any(path: Path) -> pd.DataFrame:
    """Baca csv/xlsx. Header diasumsikan di baris pertama."""
    suffix = path.suffix.lower()
    if suffix in {".csv", ".txt"}:
        return pd.read_csv(path, encoding="utf-8-sig", low_memory=False)
    if suffix in {".xlsx", ".xlsm"}:
        return pd.read_excel(path)
    if suffix == ".xlsb":
        return pd.read_excel(path, engine="pyxlsb")
    if suffix in {".json", ".jsonl"}:
        return pd.read_json(path, lines=(suffix == ".jsonl"))
    if suffix == ".parquet":
        # Tab Siteref menghasilkan .parquet; tanpa cabang ini siteref hasil
        # konversi app ini sendiri ditolak saat ingest, dan SELURUH baris
        # masuk arsip tanpa site_id.
        return pd.read_parquet(path)
    raise ValidationError(f"format tidak didukung: {suffix}")


# ---------------------------------------------------------------------------
# Pemetaan kolom
# ---------------------------------------------------------------------------


def map_columns(
    columns: list[str], catalog: pd.DataFrame, tech: str
) -> tuple[dict[str, str], dict[str, str], list[str]]:
    """
    Pisahkan kolom jadi tiga kelompok:
      dimensions  : nama file -> nama baku
      indicators  : nama file -> indicator_code
      unmatched   : tidak dikenali
    """
    lookup = {
        normalize_indicator_name(name): code
        for name, code in zip(
            catalog.loc[catalog["tech"] == tech, "indicator_name"],
            catalog.loc[catalog["tech"] == tech, "indicator_code"],
        )
    }

    dimensions: dict[str, str] = {}
    indicators: dict[str, str] = {}
    unmatched: list[str] = []
    aliased: list[tuple[str, str]] = []

    for column in columns:
        bare = re.sub(r"^\([^)]*\)\s*", "", str(column)).strip()  # '(4G Cell FDD)Band'
        for pattern, canonical in DIMENSION_PATTERNS.items():
            if re.search(pattern, bare, flags=re.I):
                dimensions[column] = canonical
                break
        else:
            clean = normalize_indicator_name(column)
            code = lookup.get(clean)
            if code is None:
                target = COLUMN_ALIASES.get(clean)
                if target and target in lookup:
                    code, _ = lookup[target], aliased.append((clean, target))
            if code:
                indicators[column] = code
            else:
                unmatched.append(column)

    for source_name, target_name in aliased:
        print(f"  [alias] '{source_name}' -> '{target_name}'")

    return dimensions, indicators, unmatched


# ---------------------------------------------------------------------------
# Validasi
# ---------------------------------------------------------------------------


def validate(
    frame: pd.DataFrame, indicators: dict, unmatched: list, total: int, grain: str
) -> list[str]:
    """Kembalikan daftar peringatan. Masalah fatal dilempar sebagai ValidationError."""
    notes: list[str] = []

    if "time" not in frame.columns:
        # Rekonstruksi dari Date + Hour bila timestamp penuh tidak ada.
        if "date_part" in frame.columns and "hour_part" in frame.columns:
            frame["time"] = pd.to_datetime(frame["date_part"], errors="coerce") + pd.to_timedelta(
                pd.to_numeric(frame["hour_part"], errors="coerce"), unit="h"
            )
        elif "date_part" in frame.columns:
            frame["time"] = pd.to_datetime(frame["date_part"], errors="coerce")
        else:
            raise ValidationError("kolom waktu tidak ditemukan")
    if "entity" not in frame.columns:
        raise ValidationError("kolom cell/MOEntity tidak ditemukan")
    if not indicators:
        raise ValidationError("tidak ada satu pun kolom indikator yang dikenali katalog")

    ratio = len(unmatched) / total if total else 0
    if ratio > MAX_UNMATCHED_RATIO:
        raise ValidationError(
            f"{len(unmatched)}/{total} kolom tidak dikenali ({ratio:.0%}) — "
            f"format kemungkinan berbeda. Contoh: {unmatched[:5]}"
        )
    if unmatched:
        notes.append(f"{len(unmatched)} kolom diabaikan: {unmatched[:5]}")

    frame["time"] = pd.to_datetime(frame["time"], errors="coerce")
    if frame["time"].isna().any():
        raise ValidationError(f"{int(frame['time'].isna().sum())} baris waktunya tidak terbaca")

    dates = frame["time"].dt.date.unique()
    if len(dates) > 1:
        notes.append(f"file memuat {len(dates)} tanggal: {min(dates)}..{max(dates)}")

    if grain == "1H":
        hours = frame["time"].dt.hour.nunique()
        if hours < MIN_HOURS_PER_DAY:
            notes.append(
                f"hanya {hours}/24 jam terisi — hari ditandai PARSIAL. Tarik ulang "
                f"besok untuk melengkapinya (partisi akan ditimpa utuh, tidak dobel)"
            )

    duplicates = frame.duplicated(subset=["time", "entity"]).sum()
    if duplicates:
        # PMOWS bisa memuat dua cell bernama sama: cell vendor lama (sebelum swap) tanpa data dan cell baru
        # dengan data (uji 8 Okt: SR4G18_441C214E_4 ERICSSON kosong + HUAWEI berisi). Baris duplikat yang
        # SEMUA indikatornya kosong/0 dibuang; duplikat yang sama-sama berisi tetap ditolak (konflik nyata).
        cols = [c for c in indicators if c in frame.columns]
        vals = frame[cols].apply(pd.to_numeric, errors="coerce")
        kosong = (vals.isna() | vals.eq(0)).all(axis=1)
        dup = frame.duplicated(subset=["time", "entity"], keep=False)
        buang = dup & kosong
        if buang.any():
            contoh = sorted(frame.loc[buang, "entity"].astype(str).unique())[:5]
            frame.drop(index=frame.index[buang], inplace=True)
            notes.append(f"{int(buang.sum())} baris duplikat (time, entity) tanpa data dibuang — cell bernama sama, "
                         f"contoh {contoh}")
        duplicates = frame.duplicated(subset=["time", "entity"]).sum()
    if duplicates:
        raise ValidationError(f"{duplicates} baris duplikat pada (time, entity) di file sumber, keduanya berisi data")

    return notes


# ---------------------------------------------------------------------------
# Normalisasi ke bentuk long
# ---------------------------------------------------------------------------


def to_long(
    frame: pd.DataFrame, indicators: dict[str, str], catalog: pd.DataFrame,
    tech: str, grain: str,
) -> pd.DataFrame:
    # date/hour diturunkan ulang dari 'time' di bawah; buang pecahan aslinya.
    frame = frame.drop(columns=["date_part", "hour_part"], errors="ignore")
    dimension_cols = [c for c in frame.columns if c not in indicators]

    long = frame.melt(
        id_vars=dimension_cols,
        value_vars=list(indicators),
        var_name="source_column",
        value_name="value",
    )
    long["indicator_code"] = long["source_column"].map(indicators)
    long["value"] = pd.to_numeric(long["value"], errors="coerce")

    meta = (
        catalog.loc[
            catalog["tech"] == tech,
            ["indicator_code", "indicator_name", "base_metric", "role", "model_type"],
        ]
        .drop_duplicates("indicator_code")
    )
    long = long.merge(meta, on="indicator_code", how="left")

    long["tech"] = tech
    long["grain"] = grain
    long["date"] = long["time"].dt.date
    long["hour"] = long["time"].dt.hour.astype("int8")

    for optional in ["band", "operator", "vendor", "system", "txrx_mode",
                     "site_id", "cluster", "msc"]:
        if optional not in long.columns:
            long[optional] = pd.NA

    # Kolom yang nilainya berulang ratusan kali per berkas. Disimpan sebagai
    # `category` supaya teksnya hanya sekali di memori, bukan sekali per baris.
    # Bentuk long memperbanyak baris sebanyak jumlah indikator (87x untuk
    # template sekarang), jadi tanpa ini satu berkas 0,3 MB membengkak jadi
    # 16 MB — dan 134 berkas sekaligus menghabiskan berGB RAM.
    CATEGORICAL = (
        "tech", "grain", "entity", "site_id", "cluster", "band", "operator",
        "vendor", "system", "txrx_mode", "msc", "site_source", "cluster_source",
        "indicator_code", "indicator_name", "base_metric", "role",
        "model_type", "source", "batch_id",
    )

    keep = [
        "date", "tech", "grain", "time", "hour", "day_complete", "entity", "site_id", "cluster",
        "band", "operator", "vendor", "system", "txrx_mode",
        "indicator_code", "indicator_name", "base_metric", "role", "model_type",
        "value", "source", "batch_id", "ingested_at",
        # msc = kolom MSC/Tower apa adanya dari tarikan; site_source mencatat
        # dari mana site_id akhirnya berasal.
        "msc", "site_source", "cluster_source",
    ]
    long = long.reindex(columns=keep)
    for column in CATEGORICAL:
        if column not in long.columns:
            continue
        # Disamakan jadi teks lebih dulu. Kolom identitas dari .xlsb bisa
        # bercampur tipe — nama cell 2G muncul sebagai angka (19374) untuk
        # sebagian baris dan teks untuk sebagian lain. Kategori dengan
        # kategori bertipe campur gagal didaftarkan ke DuckDB dengan pesan
        # "Unable to cast numpy.ndarray", yang sama sekali tidak menyebut
        # penyebabnya.
        values = long[column]
        if str(values.dtype) == "category":
            # Kategori yang isinya sudah seragam tidak perlu dibongkar sama
            # sekali. Membongkar lalu menyusun ulang adalah bagian termahal
            # dari to_long: pada 740 ribu baris, langkah ini saja 4,4 detik
            # dari total 4,7.
            if values.cat.categories.map(type).nunique() == 1:
                continue
            values = values.astype("object")

        if values.dtype == object:
            # Hanya kolom bertipe object yang mungkin bercampur. Dicek dulu,
            # dan pengubahan ke teks dilakukan hanya kalau memang campur —
            # bukan pada setiap kolom.
            contoh = values.dropna()
            campur = (contoh.head(5000).map(type).nunique() > 1
                      if len(contoh) else False)
            if campur:
                mask = values.notna()
                values = values.copy()
                values.loc[mask] = values.loc[mask].astype(str)
            long[column] = values
        long[column] = long[column].astype("category")
    if "date" in long.columns:
        # `.dt.date` menghasilkan objek date Python per baris — satu objek
        # kecil dikalikan jutaan baris justru jadi kolom termahal. datetime64
        # menyimpannya sebagai satu angka 8 byte.
        long["date"] = pd.to_datetime(long["date"])
    return long


def resolve_site(long: pd.DataFrame) -> pd.DataFrame:
    """
    Tentukan site_id akhir dan catat asalnya.

    Urutannya siteref dulu, baru kolom MSC dari tarikan. Siteref lebih
    lengkap — pada kasus 2G Karawang siteref menutup 100% baris sementara
    kolom Tower dari berkas hanya 51,9% — tapi kolom MSC yang terisi jauh
    lebih baik daripada tidak ada sama sekali.

    Tanpa langkah ini kolom MSC terbaca sebagai dimensi lalu dibuang, dan
    site_id selalu kosong meski tarikannya sudah memuat MSC.
    """
    for column in ("site_id", "msc"):
        if column not in long.columns:
            long[column] = pd.NA

    def blank(series):
        text = series.astype("string").str.strip()
        return text.isna() | text.isin(["", "0", "nan", "None", "<NA>"])

    from_ref = ~blank(long["site_id"])
    from_msc = blank(long["site_id"]) & ~blank(long["msc"])

    long["site_id"] = long["site_id"].astype("string")
    long.loc[from_msc, "site_id"] = long.loc[from_msc, "msc"].astype("string")
    long.loc[blank(long["site_id"]), "site_id"] = pd.NA

    long["site_source"] = pd.NA
    long.loc[from_ref, "site_source"] = "siteref"
    long.loc[from_msc, "site_source"] = "msc"

    total = len(long)
    if total:
        counts = long["site_source"].value_counts(dropna=False).to_dict()
        unknown = int(long["site_id"].isna().sum())
        parts = [f"siteref {counts.get('siteref', 0):,}", f"MSC {counts.get('msc', 0):,}"]
        if unknown:
            parts.append(f"TANPA SITE {unknown:,}")
        print(f"  site_id: " + ", ".join(parts) +
              (f"  ({long.loc[long['site_id'].isna(), 'entity'].nunique()} cell "
               f"tanpa site)" if unknown else ""))
    return long


#: Kolom siteref yang boleh dipakai melengkapi tarikan, beserta nama bakunya.
#: Ekspor PMOWS sering tidak lengkap untuk kolom identitas ini, dan siteref
#: yang menutupinya.
SITEREF_COLUMNS = {
    "site id": "site_id", "site_id": "site_id", "siteid": "site_id",
    "tower": "site_id", "tower id": "site_id", "towerid": "site_id",
    "cluster": "cluster", "cluster name": "cluster", "new cluster name": "cluster",
    "band": "band", "layer": "band", "vendor": "vendor", "system": "system",
    "txrxmode": "txrx_mode", "txrx mode": "txrx_mode",
    "operator": "operator",
}


def enrich_siteref(long: pd.DataFrame, siteref_path: Path | None) -> pd.DataFrame:
    """
    Lengkapi kolom identitas yang kosong dari siteref.

    ATURAN YANG TIDAK BOLEH DILANGGAR: nilai dari tarikan adalah SUMBER
    UTAMA; siteref hanya mengisi yang kosong. Versi lama alat lain membuang
    kolom asli lalu membangunnya ulang sepenuhnya dari siteref, dan akibatnya
    setiap cell yang tidak dikenal siteref kehilangan Vendor, System,
    TxRxMode, dan BAND-nya — padahal nilainya ada di berkas tarikan. Pada
    data nyata itu menurunkan kelengkapan sampai 28,9%.

    Di-bake saat ingest supaya arsip berdiri sendiri — tidak ada external
    link yang bisa putus saat berkasnya dikirim ke orang lain.
    """
    if not siteref_path or not siteref_path.exists():
        return long
    try:
        ref = read_any(siteref_path)
    except Exception as error:
        # Siteref itu pengayaan opsional. Kalau tidak terbaca, Site ID dan
        # Cluster kosong — data tetap masuk arsip. Menggagalkan ingest karena
        # ini berarti kehilangan data hourly yang retensinya pendek.
        print(f"  [catatan] siteref dilewati ({siteref_path.name}): {error}")
        return long
    ref.columns = [str(c).strip().lower() for c in ref.columns]
    entity_col = next((c for c in ref.columns if "entity" in c or "cell" in c), None)
    if not entity_col:
        print(f"  [catatan] siteref dilewati: tidak ada kolom cell/MOEntity di "
              f"{siteref_path.name}")
        return long
    take: dict[str, str] = {}
    for column in ref.columns:
        target = SITEREF_COLUMNS.get(column)
        # Kolom pertama yang cocok menang; siteref kadang punya beberapa kolom
        # yang memetakan ke tujuan sama (mis. Tower dan Site ID).
        if target and target not in take.values():
            take[column] = target
    if not take:
        print(f"  [catatan] siteref tidak punya kolom yang dikenali "
              f"({siteref_path.name})")
        return long

    ref = ref[[entity_col, *take]].rename(columns={entity_col: "entity", **take})
    ref = ref.drop_duplicates("entity")
    ref["entity"] = ref["entity"].astype(str).str.strip()

    long["entity"] = long["entity"].astype(str)
    long = long.merge(ref.add_suffix("_ref").rename(columns={"entity_ref": "entity"}),
                      on="entity", how="left")

    # Asal cluster dicatat SEBELUM pengisian, supaya bisa dibedakan mana yang
    # memang datang dari tarikan dan mana yang ditambal siteref. Tanpa ini,
    # setelah pengisian keduanya terlihat sama persis.
    if "cluster" in long.columns:
        awal = long["cluster"].astype("string").str.strip()
        ada = ~(awal.isna() | awal.isin(["", "0", "nan", "None", "<NA>"]))
        # Dihitung PER CELL, sama seperti pengisiannya. Tarikan sering hanya
        # mengisi sebagian baris satu cell; kalau ditandai per baris, cell yang
        # nilainya datang dari tarikan akan terlabeli siteref hanya karena
        # baris itu kebetulan kosong sebelum diisi.
        punya = ada.groupby(long["entity"].astype(object), observed=True).any()
        dari_tarikan = long["entity"].astype(object).map(punya).fillna(False)
    else:
        dari_tarikan = pd.Series(False, index=long.index)

    terisi: list[str] = []
    for target in dict.fromkeys(take.values()):
        source_column = f"{target}_ref"
        if source_column not in long.columns:
            continue
        if target not in long.columns:
            long[target] = pd.NA
        # Kolom bertipe category menolak nilai baru. Dikembalikan ke object
        # dulu; pengubahan kembali ke category dilakukan sekali di akhir.
        if str(long[target].dtype) == "category":
            long[target] = long[target].astype("object")
        original = long[target].astype("string").str.strip()
        blank = original.isna() | original.isin(["", "0", "nan", "None", "<NA>"])

        # Diisi per CELL, bukan per baris. Nilai identitas seperti Vendor dan
        # BAND adalah sifat cell — kalau diisi per baris, satu cell bisa
        # berakhir membawa dua band berbeda ketika tarikan hanya kosong di
        # sebagian barisnya. Nilai dari tarikan tetap menang; yang dipakai
        # adalah nilai tarikan yang paling sering muncul untuk cell itu.
        # Dipakai first() bawaan pandas, bukan lambda: agregasi lambda pada
        # dtype string Arrow gagal saat seluruh nilai satu cell kosong.
        by_cell = (original.where(~blank).astype(object)
                   .groupby(long["entity"].astype(object), observed=True)
                   .first())
        from_pull = long["entity"].astype(object).map(by_cell)
        merged = pd.Series(from_pull, index=long.index)
        merged = merged.where(merged.notna(),
                              long[source_column].astype(object))

        filled = int((blank & merged.notna()).sum())
        if filled:
            long[target] = merged
            terisi.append(f"{target} +{filled:,}")
        long = long.drop(columns=[source_column])

    # Kembalikan ke category setelah semua pengisian selesai — kalau tidak,
    # penghematan memori dari to_long() hilang lagi di sini.
    for target in dict.fromkeys(take.values()):
        if target in long.columns and str(long[target].dtype) != "category":
            long[target] = long[target].astype("category")

    if "cluster" in long.columns:
        akhir = long["cluster"].astype("string").str.strip()
        terisi_akhir = ~(akhir.isna()
                         | akhir.isin(["", "0", "nan", "None", "<NA>"]))
        long["cluster_source"] = pd.NA
        long.loc[dari_tarikan & terisi_akhir, "cluster_source"] = "tarikan"
        long.loc[~dari_tarikan & terisi_akhir, "cluster_source"] = "siteref"
        long["cluster_source"] = long["cluster_source"].astype("category")
        cell_cluster = long.loc[terisi_akhir, "entity"].nunique()
        semua_cell = long["entity"].nunique()
        if cell_cluster < semua_cell:
            print(f"  cluster: {cell_cluster}/{semua_cell} cell punya cluster "
                  f"— sisanya tidak ada di tarikan maupun siteref")

    total_cells = long["entity"].nunique()
    known = long.loc[long["entity"].isin(set(ref["entity"])), "entity"].nunique()
    print(f"  siteref: {known}/{total_cells} cell dikenali"
          + (f" | dilengkapi: {', '.join(terisi)}" if terisi else ""))
    if known < total_cells:
        missing = sorted(set(long["entity"].unique()) - set(ref["entity"]))[:5]
        print(f"  [catatan] {total_cells - known} cell TIDAK ada di siteref, "
              f"contoh: {missing}")
    return long


# ---------------------------------------------------------------------------
# Penulisan idempoten
# ---------------------------------------------------------------------------


def write_partitions(long: pd.DataFrame, archive: Path) -> list[str]:
    """
    Tulis per (tech, grain, date).

    ATURAN TIMPA: yang diganti adalah baris milik CELL yang ada di berkas
    baru. Cell lain pada tanggal yang sama dipertahankan.

    Menghapus seluruh partisi tanggal akan menghancurkan data cluster lain
    yang kebetulan bertanggal sama — tarikan harian dilakukan per cluster,
    jadi satu tanggal wajar diisi oleh beberapa berkas berbeda. Penggantian
    per cell tetap idempoten: berkas yang sama menghasilkan himpunan cell
    yang sama, jadi hasilnya identik berapa kali pun diulang.

    Tiap partisi ditulis ke folder sementara lalu di-rename — supaya proses
    yang terputus tidak meninggalkan Parquet terpotong (footer Parquet ada di
    akhir berkas; berkas terpotong tidak bisa dibaca sama sekali).
    """
    written: list[str] = []
    # Folder arsip belum tentu ada: jalur SSV bisa dipanggil langsung tanpa
    # melewati main() yang biasanya membuatnya lebih dulu.
    archive.mkdir(parents=True, exist_ok=True)
    connection = duckdb.connect()

    for (tech, grain, date), chunk in long.groupby(
            ["tech", "grain", "date"], sort=True, observed=True):
        # `date` kini datetime64, jadi str()-nya membawa jam. Nama folder
        # partisi harus tetap YYYY-MM-DD — spasi dan titik dua di nama folder
        # menyulitkan di Windows dan memecah pembacaan hive_partitioning.
        date = pd.Timestamp(date).strftime("%Y-%m-%d")
        target = archive / f"tech={tech}" / f"grain={grain}" / f"date={date}"
        existing_file = target / "data.parquet"
        kept = 0
        if existing_file.exists():
            old = pd.read_parquet(existing_file)
            # Kunci penggantian adalah (entity, indicator_code), bukan entity
            # saja. Tarikan bisa memakai template berbeda: kalau berkas baru
            # membawa lebih sedikit indikator, mengganti seluruh baris cell
            # akan menghapus indikator yang sebelumnya sudah ada padahal
            # nilainya masih sah.
            # Dibandingkan lewat MultiIndex, bukan daftar tuple Python:
            # membangun jutaan tuple satu per satu memakan memori berkali
            # lipat dari datanya sendiri.
            incoming_index = pd.MultiIndex.from_frame(
                chunk[["entity", "indicator_code"]].astype(str).dropna())
            old_index = pd.MultiIndex.from_frame(
                old[["entity", "indicator_code"]].astype(str))
            replace_mask = pd.Series(old_index.isin(incoming_index),
                                     index=old.index)
            keep = old[~replace_mask]
            replaced = old[replace_mask]
            kept = int(keep["entity"].nunique())
            kept_indicators = int(
                keep.loc[keep["entity"].isin(chunk["entity"].unique()),
                         "indicator_code"].nunique())
            if kept_indicators:
                print(f"  [catatan] {date}: {kept_indicators} indikator lama "
                      f"dipertahankan untuk cell yang sama — berkas baru "
                      f"memakai template yang lebih sempit")

            # Peringatkan kalau berkas baru justru membawa lebih sedikit nilai
            # untuk cell yang sama — biasanya tanda tarikan lama diimpor ulang
            # menimpa tarikan yang sudah lebih lengkap.
            if len(replaced):
                before = int(replaced["value"].notna().sum())
                after = int(chunk[chunk["entity"].isin(
                    set(replaced["entity"].unique()))]["value"].notna().sum())
                if after < before:
                    print(f"  [catatan] {date}: data pengganti lebih sedikit "
                          f"({after:,} vs {before:,} nilai) untuk "
                          f"{replaced['entity'].nunique()} cell — periksa apakah "
                          f"berkas ini memang lebih baru")
            if len(keep):
                chunk = pd.concat([keep, chunk], ignore_index=True)

        staging = Path(tempfile.mkdtemp(prefix=".staging_", dir=str(archive)))
        try:
            connection.register("chunk", chunk)
            # Diurutkan supaya zonemap row-group efektif saat filter per site/cell.
            connection.execute(
                f"""
                COPY (SELECT * FROM chunk ORDER BY site_id, entity, indicator_code, time)
                TO '{staging.as_posix()}/data.parquet'
                (FORMAT parquet, COMPRESSION zstd)
                """
            )
            connection.unregister("chunk")
            if target.exists():
                shutil.rmtree(target)  # tulis ulang utuh, bukan append
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(staging / "data.parquet"), str(target.with_suffix(".tmp")))
            target.mkdir(parents=True, exist_ok=True)
            shutil.move(str(target.with_suffix(".tmp")), str(target / "data.parquet"))
            note = f" (+{kept} cell lama dipertahankan)" if kept else ""
            written.append(f"{tech}/{grain}/{date} ({len(chunk):,} baris){note}")
            del chunk
        finally:
            shutil.rmtree(staging, ignore_errors=True)

    connection.close()
    return written


def list_batches(archive: Path, limit: int = 30) -> list[dict]:
    """Riwayat ingest terbaru dari ledger, terbaru di atas."""
    ledger = archive / "_ledger.jsonl"
    if not ledger.exists():
        return []
    records = []
    for line in ledger.read_text(encoding="utf-8").splitlines():
        try:
            records.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    undone = {r.get("batch_id") for r in records if r.get("status") == "undo"}
    ok = [r for r in records if r.get("status") == "ok" and r.get("batch_id") and r["batch_id"] not in undone]
    return list(reversed(ok))[:limit]


def undo_batch(archive: Path, batch_id: str) -> dict:
    """
    Buang seluruh baris milik satu batch dari arsip.

    BATASNYA PENTING: ini MENGHAPUS, bukan mengembalikan. Kalau batch itu
    sempat menimpa data dari tarikan sebelumnya, data lama tidak kembali —
    yang tersisa adalah lubang. Setelah undo, tarik ulang berkas yang benar.
    """
    removed = 0
    touched: list[str] = []
    emptied: list[str] = []
    for parquet in sorted(archive.rglob("*.parquet")):
        frame = pd.read_parquet(parquet)
        if "batch_id" not in frame.columns:
            continue
        mask = frame["batch_id"] == batch_id
        if not mask.any():
            continue
        removed += int(mask.sum())
        rest = frame[~mask]
        label = "/".join(parquet.parts[-3:-1])
        touched.append(label)
        if rest.empty:
            shutil.rmtree(parquet.parent, ignore_errors=True)
            emptied.append(label)
        else:
            staging = parquet.with_suffix(".tmp")
            rest.to_parquet(staging, index=False, compression="zstd")
            staging.replace(parquet)

    append_ledger(archive, {
        "status": "undo", "batch_id": batch_id, "rows_removed": removed,
        "partitions": touched, "partitions_deleted": emptied,
        "ingested_at": datetime.now(timezone.utc),
    })
    return {"rows_removed": removed, "partitions": touched, "emptied": emptied}


def append_ledger(archive: Path, record: dict) -> None:
    ledger = archive / "_ledger.jsonl"
    ledger.parent.mkdir(parents=True, exist_ok=True)
    with ledger.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(record, default=str) + "\n")


def already_ingested(archive: Path, fingerprint: str) -> dict | None:
    ledger = archive / "_ledger.jsonl"
    if not ledger.exists():
        return None
    records = [json.loads(l) for l in ledger.read_text(encoding="utf-8").splitlines() if l.strip()]
    undone = {r.get("batch_id") for r in records if r.get("status") == "undo"}
    for record in records:
        # Batch yang sudah di-undo tidak lagi menghalangi ingest ulang berkas yang sama.
        if (record.get("fingerprint") == fingerprint and record.get("status") == "ok"
                and record.get("batch_id") not in undone):
            return record
    return None


# ---------------------------------------------------------------------------
# Orkestrasi
# ---------------------------------------------------------------------------


def ingest_one(
    path: Path, catalog: pd.DataFrame, archive: Path, siteref: Path | None,
    source_tag: str, dry_run: bool, force: bool, grain_override: str | None = None,
) -> bool:
    print(f"\n=== {path.name}")
    if (Path(archive) / "_READONLY.txt").exists() and not dry_run:
        # F7-14: arsip PMOWS lama read-only sejak semua pembaca pindah ke store bersama (state/kpi)
        raise PermissionError(f"arsip lama {archive} read-only (F7-14) — tarikan masuk ke store bersama (arsip_kpi.ingest)")
    fingerprint = file_fingerprint(path)

    seen = already_ingested(archive, fingerprint)
    if seen and not force:
        print(f"  [LEWAT] isi file identik sudah masuk pada {seen['ingested_at']}")
        return True

    tech = detect_tech_file(path)
    if not tech:
        print(f"  [GAGAL] teknologi tidak terbaca dari nama file")
        return False

    frame = read_any(path)
    total_columns = len(frame.columns)
    dimensions, indicators, unmatched = map_columns(list(frame.columns), catalog, tech)

    print(f"  tech={tech}  kolom: {len(dimensions)} dimensi, "
          f"{len(indicators)} indikator, {len(unmatched)} tak dikenali")

    frame = frame.rename(columns=dimensions)

    # Waktu harus terbaca dulu sebelum granularitas bisa ditebak.
    try:
        notes = validate(frame, indicators, unmatched, total_columns, "UNKNOWN")
    except ValidationError as error:
        print(f"  [TOLAK] {error}")
        append_ledger(archive, {
            "file": path.name, "fingerprint": fingerprint, "status": "rejected",
            "reason": str(error), "ingested_at": datetime.now(timezone.utc),
        })
        return False

    if grain_override:
        grain, reason = grain_override, "ditentukan lewat --grain"
    else:
        grain, reason = detect_grain(frame)
    print(f"  grain={grain} ({reason})")

    if grain == "1H":
        hours = frame["time"].dt.hour.nunique()
        if hours < MIN_HOURS_PER_DAY:
            notes.append(
                f"hanya {hours}/24 jam terisi — hari ditandai PARSIAL. Tarik ulang "
                f"besok untuk melengkapinya (partisi akan ditimpa utuh, tidak dobel)"
            )

    for note in notes:
        print(f"  [catatan] {note}")

    batch_id = f"{datetime.now(timezone.utc):%Y%m%dT%H%M%S}-{fingerprint[:6]}"
    long = to_long(frame, indicators, catalog, tech, grain)
    # Tandai hari yang belum penuh 24 jam. Tarikan "sampai jam sekarang"
    # menghasilkan partisi parsial yang akan ditimpa utuh saat ditarik ulang
    # besok — tapi selama masih parsial, rollup daily untuk hari itu TIDAK
    # boleh dibandingkan dengan hari-hari penuh.
    if grain == "1H":
        # PMOWS memancarkan baris untuk 24 jam penuh meski datanya baru
        # terisi sampai jam tarikan. Menghitung jam yang ADA barisnya membuat
        # hari setengah kosong terbaca lengkap — yang dihitung harus jam yang
        # benar-benar punya nilai.
        filled = long.loc[long["value"].notna(), ["date", "hour"]]
        hours_with_data = filled.groupby("date")["hour"].nunique()
        long["day_complete"] = (long["date"].map(hours_with_data)
                                .fillna(0).ge(24).astype("boolean"))
    else:
        # daily/BH memang 1 baris per cell per hari — selalu dianggap lengkap
        long["day_complete"] = pd.Series(True, index=long.index, dtype="boolean")
    long["source"] = source_tag
    long["batch_id"] = batch_id
    long["ingested_at"] = datetime.now(timezone.utc)
    long = enrich_siteref(long, siteref)
    long = resolve_site(long)

    non_null = int(long["value"].notna().sum())
    print(f"  {len(long):,} baris long, {non_null:,} bernilai "
          f"({non_null / max(len(long), 1):.0%}), {long['entity'].nunique()} cell")

    if dry_run:
        print("  [DRY-RUN] tidak ada yang ditulis")
        return True

    written = write_partitions(long, archive)
    for item in written:
        print(f"  [TULIS] {item}")

    append_ledger(archive, {
        "file": path.name, "fingerprint": fingerprint, "status": "ok",
        "tech": tech, "grain": grain, "batch_id": batch_id, "source": source_tag,
        "rows": len(long), "non_null": non_null,
        "cells": int(long["entity"].nunique()),
        "dates": sorted({str(d) for d in long["date"]}),
        "hours": int(long["hour"].nunique()),
        "partial_days": sorted({str(d) for d in long.loc[~long["day_complete"], "date"]}),
        "unmatched_columns": unmatched,
        "notes": notes,
        "ingested_at": datetime.now(timezone.utc),
    })

    # Lepas eksplisit sebelum berkas berikutnya. Tanpa ini, bingkai lama
    # masih dipegang saat berkas berikutnya dibaca, sehingga puncak memori
    # jadi penjumlahan dua berkas — dan pada 134 berkas berturut-turut,
    # pembersihan otomatis Python tidak cukup cepat mengejar.
    del long, frame
    gc.collect()
    return True


def main() -> None:
    parser = argparse.ArgumentParser(description="Ingest tarikan PMOWS ke arsip Parquet")
    parser.add_argument("files", nargs="*")
    parser.add_argument("--archive", default="./archive")
    parser.add_argument("--catalog", default="./indicator_catalog.parquet")
    parser.add_argument("--siteref", default=None)
    parser.add_argument("--source", default="daily_auto",
                        help="'daily_auto' untuk tarikan rutin, 'manual' untuk file drop")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--grain", choices=list(GRAINS), default=None,
                        help="paksa granularitas; default dideteksi dari bentuk data")
    parser.add_argument("--list-batches", action="store_true",
                        help="tampilkan riwayat ingest lalu keluar")
    parser.add_argument("--undo", default=None, metavar="BATCH_ID",
                        help="buang seluruh baris milik satu batch lalu keluar")
    parser.add_argument("--force", action="store_true",
                        help="proses ulang walau fingerprint sudah ada di ledger")
    args = parser.parse_args()

    archive = Path(args.archive)
    archive.mkdir(parents=True, exist_ok=True)

    if args.list_batches:
        for record in list_batches(archive):
            dates = record.get("dates") or []
            span = f"{dates[0]}..{dates[-1]}" if dates else "-"
            print(f"{record['batch_id']}  {str(record.get('file'))[:40]:42s} "
                  f"{record.get('rows', 0):>9,} baris  {span}")
        return

    if args.undo:
        result = undo_batch(archive, args.undo)
        print(f"{result['rows_removed']:,} baris dibuang dari "
              f"{len(result['partitions'])} partisi.")
        if result["emptied"]:
            print(f"{len(result['emptied'])} partisi jadi kosong dan dihapus.")
        print("Ini menghapus, bukan mengembalikan. Unggah ulang berkas yang benar "
              "kalau datanya memang seharusnya ada.")
        return

    if not args.files:
        parser.error("sebutkan berkas, atau pakai --list-batches / --undo")

    catalog = pd.read_parquet(args.catalog)
    siteref = Path(args.siteref) if args.siteref else None

    results = [
        ingest_one(Path(f), catalog, archive, siteref, args.source,
                   args.dry_run, args.force, args.grain)
        for f in args.files
    ]
    ok = sum(results)
    print(f"\n{ok}/{len(results)} file berhasil.")
    sys.exit(0 if ok == len(results) else 1)


if __name__ == "__main__":
    main()
