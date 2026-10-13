# [F1] dipindah dari cluster_siteref_toolkit/tools/export_to_parquet.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
export_to_parquet.py — konversi sekali ekspor PMOWS raksasa jadi Parquet

MASALAH YANG DIPECAHKAN
-----------------------
Ekspor seperti 4GBTS@LTE Cell (2,29 GB) dan 5GBTS@NR Cell (285 MB) dipakai
SETIAP HARI untuk generate template, padahal isinya jarang berubah. Membaca
ulang file mentahnya tiap hari itu mahal, dan sebagian cara membacanya bahkan
tidak mungkin.

Diukur pada file uji 0,99 GB / 8 juta baris / 14 kolom:

    pandas read_csv penuh              OOM-killed
    pandas read_csv usecols 2 kolom    OOM-killed
    streaming modul csv                12,1 detik    136 MB RAM
    KONVERSI sekali -> parquet         53,9 detik -> 74 MB  (13,7x lebih kecil)
    duckdb atas parquet (harian)        1,0 detik    159 MB RAM

Jadi: konversi sekali, lalu harian jadi 12x lebih cepat dan 13,7x lebih kecil
di disk. Biaya konversinya dibayar sekali per pembaruan ekspor — dan ekspor
ini diperbarui hitungan bulan, bukan hari.

PENJAGA KESEGARAN
-----------------
Setiap Parquet ditemani file .meta.json berisi nama, ukuran, dan mtime sumber
aslinya. Skrip pemakai bisa memanggil check_freshness() untuk tahu kalau CSV
sumbernya lebih baru dari Parquet-nya.

Ini bukan kemewahan. Pernah terjadi builder memakai GCell September 2025
padahal ada versi Maret 2026 di folder yang sama, dan tidak ada yang
memberitahu selama berbulan-bulan. Parquet basi adalah bentuk kesalahan yang
sama, hanya lebih senyap karena filenya kelihatan baru.

PEMAKAIAN
---------
    py export_to_parquet.py "object_groups(4G)/4GBTS@LTE Cell.csv"

    # tambahkan kolom site_code turunan (segmen tengah dari nama NE)
    py export_to_parquet.py "...csv" --derive-site-code "eNodeB Name(*)"

    # periksa apakah parquet masih segar
    py export_to_parquet.py "...csv" --check-only
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from pathlib import Path

CHUNK = 500_000
SITE_CODE_RE = re.compile(r"#([^#]+)#")


def human(n):
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.1f} {u}"
        n /= 1024


def meta_path(parquet: Path) -> Path:
    return parquet.with_suffix(parquet.suffix + ".meta.json")


def check_freshness(parquet: Path) -> tuple[bool, str]:
    """(segar, pesan). Dipanggil skrip pemakai sebelum memakai Parquet."""
    if not parquet.is_file():
        return False, f"Parquet belum ada: {parquet.name}"
    mp = meta_path(parquet)
    if not mp.is_file():
        return True, f"{parquet.name} ada, tapi tanpa .meta.json — kesegarannya tidak bisa diperiksa."
    meta = json.loads(mp.read_text(encoding="utf-8"))
    src = Path(meta["source_path"])
    if not src.is_file():
        return True, f"Sumber {src.name} tidak ditemukan sekarang; Parquet dipakai apa adanya."
    st = src.stat()
    if int(st.st_mtime) != int(meta["source_mtime"]) or st.st_size != meta["source_size"]:
        return False, (
            f"SUMBER BERUBAH sejak konversi.\n"
            f"  saat konversi : {human(meta['source_size'])}, "
            f"{time.strftime('%Y-%m-%d %H:%M', time.localtime(meta['source_mtime']))}\n"
            f"  sekarang      : {human(st.st_size)}, "
            f"{time.strftime('%Y-%m-%d %H:%M', time.localtime(st.st_mtime))}\n"
            f"  Konversi ulang sebelum dipakai.")
    return True, (f"{parquet.name} segar "
                  f"({meta['rows']:,} baris, dikonversi {meta['converted_at'][:16]}).")


def sniff_header_row(path: Path, max_scan=20):
    """Cari baris header berdasarkan isi.

    Ekspor Object Tree menaruh 2 baris metadata di atas header; ekspor PRS
    punya 6. Mengunci ke posisi tetap akan salah baca pada salah satunya.
    """
    import csv as _csv
    hints = ("enodeb name", "gnodeb name", "ne name", "cell name", "moentity")
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        for i, row in enumerate(_csv.reader(f)):
            if i >= max_scan:
                break
            if any(any(h in str(c).lower() for h in hints) for c in row):
                return i, [str(c).strip() for c in row]
    return None, None


def convert(src: Path, out: Path, derive_col: str | None, log=print):
    import pandas as pd
    import pyarrow as pa
    import pyarrow.parquet as pq

    hdr_i, header = sniff_header_row(src)
    if hdr_i is None:
        raise SystemExit(f"{src.name}: baris header tidak ketemu dalam 20 baris pertama.")
    log(f"  header di baris {hdr_i + 1}: {header[:4]}{' ...' if len(header) > 4 else ''}")

    writer, rows, t0 = None, 0, time.perf_counter()
    reader = pd.read_csv(src, skiprows=hdr_i, chunksize=CHUNK,
                         low_memory=False, encoding="utf-8-sig",
                         on_bad_lines="skip")
    for ch in reader:
        ch.columns = [str(c).replace("\xa0", " ").strip() for c in ch.columns]
        if derive_col:
            if derive_col not in ch.columns:
                raise SystemExit(
                    f"Kolom {derive_col!r} tidak ada.\n  tersedia: {list(ch.columns)}")
            ch["site_code"] = (ch[derive_col].astype("string")
                               .str.extract(SITE_CODE_RE, expand=False))
        # Semua kolom dijadikan string. Ekspor PMOWS mencampur teks dan angka
        # di kolom yang sama antar chunk; membiarkan pandas menebak tipe akan
        # membuat skema bergeser di tengah file dan PyArrow menolak menulis.
        for c in ch.columns:
            ch[c] = ch[c].astype("string")
        tb = pa.Table.from_pandas(ch, preserve_index=False)
        if writer is None:
            writer = pq.ParquetWriter(out, tb.schema, compression="zstd")
        writer.write_table(tb)
        rows += len(ch)
        log(f"    {rows:,} baris ...")
    if writer is None:
        raise SystemExit("Tidak ada baris data.")
    writer.close()

    st = src.stat()
    meta = {"source_path": str(src.resolve()),
            "source_name": src.name,
            "source_size": st.st_size,
            "source_mtime": int(st.st_mtime),
            "header_row": hdr_i,
            "columns": header,
            "rows": rows,
            "derived_site_code": bool(derive_col),
            "converted_at": time.strftime("%Y-%m-%dT%H:%M:%S")}
    meta_path(out).write_text(json.dumps(meta, indent=2, ensure_ascii=False),
                              encoding="utf-8")
    dt = time.perf_counter() - t0
    log(f"\n  {rows:,} baris dalam {dt:.0f} detik")
    log(f"  {human(st.st_size)}  ->  {human(out.stat().st_size)}  "
        f"({st.st_size / max(out.stat().st_size, 1):.1f}x lebih kecil)")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("source", help="CSV ekspor PMOWS")
    ap.add_argument("--out", help="default: <sumber>.parquet")
    ap.add_argument("--derive-site-code", metavar="KOLOM",
                    help="tambahkan kolom site_code dari segmen #tengah# kolom ini")
    ap.add_argument("--check-only", action="store_true",
                    help="hanya periksa kesegaran, jangan konversi")
    ap.add_argument("--force", action="store_true",
                    help="konversi ulang walau sudah segar")
    a = ap.parse_args(argv)

    src = Path(a.source)
    if not src.is_file():
        raise SystemExit(f"Tidak ada: {src}")
    out = Path(a.out) if a.out else src.with_suffix(".parquet")

    fresh, msg = check_freshness(out)
    print(f"\nSumber  : {src.name}  ({human(src.stat().st_size)})")
    print(f"Parquet : {out.name}")
    print(f"Status  : {msg}\n")

    if a.check_only:
        return 0 if fresh else 1
    if fresh and out.is_file() and not a.force:
        print("Sudah segar — tidak dikonversi ulang. Pakai --force kalau perlu.")
        return 0

    print("Mengkonversi ...")
    convert(src, out, a.derive_site_code)
    print(f"\nSelesai: {out}")
    print(f"         {meta_path(out).name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
