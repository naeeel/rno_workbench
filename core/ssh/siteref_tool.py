# [F1] dipindah dari ssh_app/siteref_tool.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
siteref_tool.py — konversi siteref .xlsb ke parquet, dan pemetaan cell -> band
==============================================================================

Dua kegunaan, satu berkas:

1. KONVERSI. Siteref aslinya .xlsb berisi ratusan ribu baris. Membacanya
   lewat pyxlsb lambat (baris demi baris, tanpa tipe data), dan itu terjadi
   SETIAP kali draf dibuat. Dikonversi sekali ke parquet, bacanya jadi jauh
   lebih cepat dan berkasnya jauh lebih kecil.

2. PEMETAAN BAND. Ambang SSH untuk QPSK/CQI/RANK2/SE dipatok per band,
   sedangkan tarikan PMOWS tidak selalu membawa kolom band yang terisi.
   Sumber kebenaran band adalah siteref — kolom `Layer` (berisi L850, L900,
   L1800, L2100, L2300). Modul ini menyiapkan pemetaan Cellname -> Layer
   yang dipakai ssh_draft saat memisahkan KPI per band.

Kolom yang diambil dari siteref sengaja sedikit: hanya yang dipakai laporan
SSH. Siteref penuh punya 25 kolom; menyimpan semuanya membuat parquet-nya
besar tanpa guna.

Pemakaian:
    python siteref_tool.py --in Siteref.xlsb --out siteref.parquet
"""

from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd

#: Nama kolom di siteref -> nama baku yang dipakai app ini.
#: Dicocokkan setelah nama kolom di-lowercase dan dirapikan spasinya, supaya
#: tahan terhadap variasi penulisan antar-terbitan siteref.
KOLOM = {
    "cellname": "entity",
    "cell name": "entity",
    "moentity": "entity",
    "layer": "band",          # <- inilah kolom band yang sebenarnya
    "band": "band",           # sebagian terbitan memakai nama ini
    "towerid": "site_id",
    "tower": "site_id",
    "tower_id": "site_id",
    "site_id": "site_id",
    "siteid": "site_id",
    "new xl id": "site_id",
    "tower id": "site_id",
    "site id": "site_id",
    "sector": "sector",
    "operator": "operator",
    "vendor": "vendor",
    "cell mimo": "cell_mimo",
    "new cluster mocn": "cluster",
    "old cluster mocn": "cluster_lama",
    "cell status (active/plan/dismantled)": "status",
}

#: Kolom yang wajib ada supaya hasil konversi berguna. Tanpa entity tidak
#: bisa di-join ke tarikan; tanpa band tidak ada gunanya untuk ambang SSH.
WAJIB = ("entity", "band")


#: Cache siteref keluaran cluster_siteref_toolkit. Bentuknya JSON, BUKAN
#: siteref mentah vendor: satu MOEntity membawa tower_id, cluster, band,
#: vendor, dan — kalau siteref-nya dibangun dari safe_siteref_cell_level.csv
#: yang baru — juga mocn_status/mocn_datetime.
#:
#: Dipisahkan begini karena cache itulah yang benar-benar dipelihara sehari-hari,
#: sementara siteref mentah vendor hanya bahan bakunya. Membaca keduanya lewat
#: satu antarmuka berarti tidak ada lagi dua sumber kebenaran yang bisa
#: menyimpang diam-diam.
KUNCI_CACHE = ("lookup", "mo_to_cluster", "clusters")

#: Nama field di dalam record cache -> nama baku app ini.
FIELD_CACHE = {
    "tower_id": "site_id",
    # [F2] cache nyata toolkit (build 7 Sep 2026) memakai 'tower' dan 'txrx', bukan
    # 'tower_id'/'txrxmode' — tanpa alias ini site_id hilang dan arsip tanpa site.
    "tower": "site_id",
    "txrx": "txrxmode",
    "band": "band",
    "cluster": "cluster",
    "old_cluster": "cluster_lama",
    "vendor": "vendor",
    "operator": "operator",
    "system": "system",
    "txrxmode": "txrxmode",
    "mocn_status": "mocn_status",
    "mocn_datetime": "mocn_datetime",
}


def _adalah_cache(path: Path) -> bool:
    if path.suffix.lower() != ".json":
        return False
    try:
        with path.open(encoding="utf-8") as berkas:
            kepala = berkas.read(4096)
    except OSError:
        return False
    if all(f'"{k}"' in kepala for k in ("lookup",)) or "mo_to_cluster" in kepala:
        return True
    # [F2] Cache asli toolkit diawali '_meta' dengan mocn_summary per cluster (puluhan KB),
    # sehingga 'lookup' tidak muncul di 4 KB pertama dan cache yang sah ditolak.
    # Bila kepala diawali '_meta', periksa kunci tingkat atas secara utuh.
    if kepala.lstrip().startswith('{"_meta"'):
        import json
        try:
            with path.open(encoding="utf-8") as berkas:
                return "lookup" in json.load(berkas)
        except (OSError, ValueError):
            return False
    return False


def baca_cache(path: Path) -> pd.DataFrame:
    """
    Baca cache siteref toolkit jadi tabel dengan kolom baku yang sama seperti
    read_siteref, sehingga pemakainya tidak perlu tahu asalnya dari mana.
    """
    import json

    with path.open(encoding="utf-8") as berkas:
        cache = json.load(berkas)
    hilang = [k for k in KUNCI_CACHE if k not in cache]
    if "lookup" in hilang:
        raise ValueError(
            f"{path.name} bukan cache siteref: kunci 'lookup' tidak ada. "
            f"Kunci yang ada: {sorted(cache)[:8]}")

    lookup = cache["lookup"]
    mo_to_cluster = cache.get("mo_to_cluster", {})
    baris = []
    for entity, record in lookup.items():
        if not isinstance(record, dict):
            continue
        satu = {"entity": str(entity).strip()}
        for asal, baku in FIELD_CACHE.items():
            if asal in record and record[asal] not in (None, ""):
                satu[baku] = record[asal]
        # cluster bisa tinggal di mo_to_cluster, bukan di record-nya
        if "cluster" not in satu and entity in mo_to_cluster:
            satu["cluster"] = mo_to_cluster[entity]
        baris.append(satu)

    frame = pd.DataFrame(baris)
    if frame.empty:
        raise ValueError(f"Cache {path.name} tidak berisi satu pun MOEntity.")
    if "band" in frame.columns:
        # Cache menyimpan band sebagai angka (1800); band_map menerima
        # keduanya, tapi dibakukan ke teks supaya sama dengan jalur siteref
        # mentah yang berisi "L1800".
        frame["band"] = frame["band"].map(
            lambda v: "" if v is None or (isinstance(v, float) and v != v) else str(v))
    return frame


def read_siteref(path: Path, sheet=0) -> pd.DataFrame:
    """
    Baca siteref dari .xlsb / .xlsx / .csv / .parquet, ATAU cache .json
    keluaran cluster_siteref_toolkit. Kembalikan hanya kolom yang dikenali,
    dengan nama yang sudah dibakukan, apa pun asalnya.
    """
    suffix = path.suffix.lower()
    if _adalah_cache(path):
        return baca_cache(path)
    if suffix == ".parquet":
        frame = pd.read_parquet(path)
    elif suffix == ".xlsb":
        try:  # calamine sudah jadi dependensi (requirements.txt); pyxlsb hanya cadangan
            frame = pd.read_excel(path, sheet_name=sheet, engine="calamine")
        except (ImportError, ValueError):
            frame = pd.read_excel(path, sheet_name=sheet, engine="pyxlsb")
    elif suffix in {".xlsx", ".xlsm"}:
        frame = pd.read_excel(path, sheet_name=sheet)
    elif suffix in {".csv", ".txt"}:
        frame = pd.read_csv(path, encoding="utf-8-sig", low_memory=False)
    elif suffix == ".json":
        raise SystemExit(
            f"{path.name} berakhiran .json tapi isinya bukan cache siteref "
            "(tidak ada kunci 'lookup').")
    else:
        raise SystemExit(f"Format tidak dikenali: {path.suffix}")

    # Sudah hasil konversi app ini — nama kolomnya sudah baku.
    if set(WAJIB).issubset(frame.columns):
        return frame

    rename: dict[str, str] = {}
    for column in frame.columns:
        key = str(column).strip().lower()
        target = KOLOM.get(key)
        # Kolom pertama yang cocok menang; siteref kadang punya beberapa
        # kolom yang memetakan ke tujuan sama.
        if target and target not in rename.values():
            rename[column] = target
    frame = frame[list(rename)].rename(columns=rename)

    kurang = [k for k in WAJIB if k not in frame.columns]
    if kurang:
        raise SystemExit(
            f"Siteref tidak punya kolom yang dibutuhkan: {kurang}.\n"
            f"Dicari nama seperti 'Cellname' dan 'Layer'. "
            f"Kolom yang terbaca: {list(frame.columns)}")

    frame["entity"] = frame["entity"].astype(str).str.strip()
    frame["band"] = frame["band"].astype(str).str.strip()
    frame = frame[frame["entity"].ne("") & frame["entity"].ne("nan")]
    # Kolom lain di siteref (Sector, TowerID, dst) kadang campur angka dan
    # tanda "-" (untuk sel non-macro) dalam satu kolom yang sama — PyArrow
    # menolak ini saat ditulis ke parquet. Dipaksa jadi teks; hanya dipakai
    # untuk ditampilkan, bukan dihitung.
    for column in frame.columns:
        if column not in ("entity", "band"):
            frame[column] = frame[column].astype(str).str.strip()
    # Satu cell satu baris. Siteref kadang memuat cell yang sama dua kali
    # (mis. baris rencana dan baris aktif); yang pertama dipakai.
    frame = frame.drop_duplicates("entity", keep="first").reset_index(drop=True)
    return frame


def convert(src: Path, dst: Path, sheet=0) -> tuple[Path, int]:
    """Konversi siteref ke parquet. Kembalikan (path, jumlah baris)."""
    frame = read_siteref(src, sheet)
    # [F2] kolom campuran angka/teks (mis. txrx 8 vs '8T8R' di cache nyata) membuat
    # parquet gagal ditulis; kolom objek dibakukan jadi teks.
    for c in frame.columns:
        if frame[c].dtype == object:
            frame[c] = frame[c].map(lambda v: None if v is None or (isinstance(v, float) and v != v) else str(v))
    dst.parent.mkdir(parents=True, exist_ok=True)
    frame.to_parquet(dst, index=False)
    return dst, len(frame)


def band_lookup(path: Path | None, sheet=0) -> dict[str, str]:
    """
    Pemetaan {Cellname: band mentah} untuk dipakai ssh_draft.

    Dict kosong kalau siteref tidak diberikan — pemanggil harus menganggap
    itu sebagai "band tidak diketahui", bukan "band tidak cocok", supaya
    KPI per band tidak diam-diam divonis dari data kosong.
    """
    if not path or not Path(path).exists():
        return {}
    frame = read_siteref(Path(path), sheet)
    return dict(zip(frame["entity"], frame["band"]))


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Konversi siteref (.xlsb/.xlsx/.csv) ke parquet yang ringan")
    parser.add_argument("--in", dest="src", required=True)
    parser.add_argument("--out", dest="dst", default="siteref.parquet")
    parser.add_argument("--sheet", default=0,
                        help="nama atau nomor sheet (default sheet pertama)")
    args = parser.parse_args()

    sheet = args.sheet
    if isinstance(sheet, str) and sheet.isdigit():
        sheet = int(sheet)

    src = Path(args.src)
    dst, jumlah = convert(src, Path(args.dst), sheet)
    besar_awal = src.stat().st_size / 1e6
    besar_akhir = dst.stat().st_size / 1e6
    print(f"{jumlah:,} cell -> {dst}")
    print(f"{besar_awal:,.1f} MB  ->  {besar_akhir:,.1f} MB")

    contoh = read_siteref(dst)
    print("\nSebaran band:")
    for band, n in contoh["band"].value_counts().items():
        print(f"  {band:<10} {n:>8,}")


if __name__ == "__main__":
    main()
