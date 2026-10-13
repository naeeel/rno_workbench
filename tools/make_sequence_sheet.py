# [F1] dipindah dari cluster_siteref_toolkit/tools/make_sequence_sheet.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
make_sequence_sheet.py — bangun sheet Sequence untuk EP workbook dari Rinjani

MASALAH YANG DIPECAHKAN
-----------------------
builder v11 mencari sheet Sequence DI DALAM ep_jabo workbook. Di folder
reference sekarang sheet itu tidak ada — EP workbook hanya punya 'EP 5G',
'EP 4G', 'G1800', dan Sheet4..Sheet16. Akibatnya enrich_sequence() tidak
pernah jalan, dan terbukti di output:

    keep_drop      0,0%      site_id_xl     0,0%      mocn_datetime  0,0%
    2G_GCELL       hilang seluruhnya (134.243 baris terbuang cluster filter)

Datanya sebenarnya ada — di Rinjani_Internal_Clean_List.xlsx sheet
'RINJANI Sitelist DB' (36.556 baris x 51 kolom). Yang menghalangi cuma nama
kolomnya sudah bergeser dari revisi yang ditulis di HEADER_MAP_JABO_SEQUENCE.

Skrip ini menerjemahkan nama kolomnya, lalu menulis sheet siap tempel.

CATATAN MEKANISME
-----------------
Sheet Sequence TIDAK menerjemahkan nama cluster lama ke kanonikal — Rinjani
tidak punya kolom cluster gaya ROH sama sekali (kedua kolom clusternya 100%
berformat H_XX.XX_CLNN_). Yang terjadi: baris GCell di-join lewat site ID,
lalu cluster kanonikal ikut terbawa dari sisi Rinjani. Itu sebabnya kolom
kunci join di bawah lebih penting daripada kolom mana pun.

DUA KOLOM KUNCI
    'New XL ID'  -> 'Site ID XL'   format JAW-JB-CBI-0305, cocok dgn tower_id
    'Site ID'    -> 'Site ID'      campuran: JAW-... untuk XL, Z... untuk SF
Keduanya dipakai builder sebagai kunci, jadi dua-duanya disertakan.

PEMAKAIAN
---------
    py make_sequence_sheet.py Rinjani_Internal_Clean_List.xlsx

    # tulis langsung sebagai sheet baru di EP workbook (salinan, aman)
    py make_sequence_sheet.py Rinjani...xlsx --into "EP JABO Compile ....xlsx"

    # batasi ke satu pulau/area agar ringan
    py make_sequence_sheet.py Rinjani...xlsx --island Jawa
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
from pathlib import Path

import pandas as pd

SHEET_SRC = "RINJANI Sitelist DB"
SHEET_OUT = "JaboSeq"
SKIPROWS = 4                      # baris spanduk 'Rinjani' di atas header

# Rinjani (nama sekarang)  ->  nama yang dicari HEADER_MAP_JABO_SEQUENCE.
# Varian lama sengaja TIDAK dihapus dari builder; di sini kita cukup
# menghasilkan nama yang dikenalinya.
COLUMN_MAP = {
    "New XL ID":                       "Site ID XL",       # kunci join utama
    "Site ID":                         "Site ID",          # kunci join kedua
    "Operator":                        "Operator",
    "Keep/Drop  (Ver 1.7 24 Jul 25)":  "Keep/Drop",
    "Macro/Micro":                     "Macro/Micro",
    "Cluster Name":                    "New Cluster Name",
    "Kabupaten":                       "Kabupaten",
    "Kecamatan":                       "Kecamatan",
    "Lat":                             "Lat",
    "Long":                            "Long",
    "RFP_VendorZone":                  "RFP_VendorZone",
    "Existing Vendor":                 "Existing Vendor",
    "Final RAN Vendor Area":           "Final Vendor",
    "Existing Core":                   "Existing Core",
    "Activity":                        "Activity",
    "Update Sequence 1.7":             "Site Sequence v5",
}

# Cadangan bila revisi Rinjani berubah lagi. Dicoba berurutan.
FALLBACK = {
    "Keep/Drop": ["Keep/Drop  (Ver 1.7 24 Jul 25)", "Keep/Drop  (Ver 1.6)",
                  "HTI Keep/ Drop Update", "HTI Keep/ Drop Original"],
    "New Cluster Name": ["Cluster Name", "HTI Cluster Name"],
    "Site Sequence v5": ["Update Sequence 1.7", "HTI Sequence Proposal v2"],
    "Final Vendor": ["Final RAN Vendor Area", "Final Vendor"],
}

CANON = re.compile(r"^H_\d{2}\.\d{2}_CL\d+_")


def clean_cols(df):
    df.columns = [str(c).replace("\n", " ").replace("\xa0", " ").strip()
                  for c in df.columns]
    return df


def build(src: Path, island: str | None, log=print):
    log(f"Membaca {src.name} [{SHEET_SRC}] ...")
    df = clean_cols(pd.read_excel(src, sheet_name=SHEET_SRC,
                                  skiprows=SKIPROWS, engine="openpyxl"))
    log(f"  {len(df):,} baris x {len(df.columns)} kolom")

    if island:
        if "Island" not in df.columns:
            raise SystemExit("Kolom 'Island' tidak ada — hapus --island.")
        before = len(df)
        df = df[df["Island"].astype(str).str.strip().str.lower() == island.lower()]
        log(f"  filter Island={island!r}: {before:,} -> {len(df):,}")
        if df.empty:
            raise SystemExit(f"Tidak ada baris untuk Island={island!r}.")

    out, used, missing = pd.DataFrame(), [], []
    for want, target in [(k, v) for k, v in COLUMN_MAP.items()]:
        col = want if want in df.columns else None
        if col is None:
            for alt in FALLBACK.get(target, []):
                if alt in df.columns:
                    col = alt
                    break
        if col is None:
            missing.append(target)
            continue
        out[target] = df[col].astype("string").fillna("")
        used.append((col, target))

    log("\n  pemetaan kolom:")
    for a, b in used:
        mark = "  (cadangan)" if a != b and a not in COLUMN_MAP else ""
        log(f"    {a:<34} -> {b}{mark}")
    if missing:
        log("\n  [WARN] tidak ketemu: {', '.join(missing)}")

    # Buang baris tanpa kunci join — tidak akan pernah cocok, hanya menambah berat.
    keys = [c for c in ("Site ID XL", "Site ID") if c in out.columns]
    if not keys:
        raise SystemExit("Tidak ada kolom kunci join sama sekali. Batal.")
    before = len(out)
    out = out[out[keys].apply(lambda r: any(str(v).strip() for v in r), axis=1)]
    if before != len(out):
        log(f"\n  {before - len(out):,} baris tanpa kunci join dibuang")

    if "New Cluster Name" in out.columns:
        kanon = out["New Cluster Name"].astype(str).str.match(CANON).mean()
        log(f"  cluster berformat kanonikal: {kanon * 100:.1f}%")
    return out


def sequence_score(cols) -> int:
    """Skor _sequence_score() builder, dihitung ulang di sini.

    Dipakai untuk membuktikan sheet ini akan diklasifikasi sebagai 'sequence'
    SEBELUM kamu menjalankan build — jauh lebih murah daripada tahu setelah
    prosesnya memakan puluhan menit.
    """
    anchors = {"NEWXLID", "SITEID_TRIM", "SITEID", "SITE ID", "SITE ID XL",
               "KEEP/DROP", "KEEP / DROP PMO", "KEEP/DROP PMO",
               "EXISTING VENDOR", "FINAL VENDOR", "NEW CLUSTER NAME 20250714",
               "NEW CLUSTER NAME", "SITE SEQUENCE V5", "CLUSTER SEQUENCE V5",
               "NR/MOCN DETAIL", "MOCN DATE"}
    cu = {str(c).upper().strip() for c in cols}
    hit = cu & anchors
    score = len(hit)
    score += 2 if cu & {"NEWXLID", "SITEID", "SITE ID", "SITE ID XL", "SITEID_TRIM"} else 0
    score += 2 if cu & {"NEW CLUSTER NAME 20250714", "NEW CLUSTER NAME",
                        "CLUSTER", "CLUSTER SEQUENCE V5"} else 0
    score += 2 if cu & {"EXISTING VENDOR", "FINAL VENDOR", "STATUS",
                        "MOCN DATE", "KEEP/DROP", "KEEP / DROP PMO"} else 0
    return score, sorted(hit)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("rinjani")
    ap.add_argument("--out", help="default: JaboSeq_<tanggal sumber>.xlsx")
    ap.add_argument("--into", help="salin EP workbook lalu tambahkan sheet ke salinannya")
    ap.add_argument("--island", help="mis. Jawa — memperkecil sheet")
    a = ap.parse_args(argv)

    src = Path(a.rinjani)
    if not src.is_file():
        raise SystemExit(f"Tidak ada: {src}")

    out_df = build(src, a.island)

    score, hit = sequence_score(out_df.columns)
    print(f"\n  anchor sequence cocok : {hit}")
    print(f"  skor _sequence_score  : {score}")
    print("  (sheet asli JaboSeq di workbook Karawang berskor 22 — "
          "pembanding yang diketahui berhasil)")
    if score < 10:
        print("  [WARN] skor rendah; builder mungkin tidak mengenalinya sebagai sequence.")

    if a.into:
        ep = Path(a.into)
        if not ep.is_file():
            raise SystemExit(f"EP workbook tidak ada: {ep}")
        dst = ep.with_name(ep.stem + "_with_seq" + ep.suffix)
        print(f"\nMenyalin {ep.name} -> {dst.name} (aslinya tidak disentuh) ...")
        shutil.copy2(ep, dst)
        with pd.ExcelWriter(dst, engine="openpyxl", mode="a",
                            if_sheet_exists="replace") as w:
            out_df.to_excel(w, sheet_name=SHEET_OUT, index=False)
        print(f"  sheet {SHEET_OUT!r} ditambahkan ({len(out_df):,} baris)")
        print(f"\nPakai file ini sebagai ep_jabo: {dst.name}")
    else:
        dst = Path(a.out) if a.out else Path(f"{SHEET_OUT}.xlsx")
        out_df.to_excel(dst, sheet_name=SHEET_OUT, index=False)
        print(f"\nDitulis: {dst}  ({len(out_df):,} baris x {len(out_df.columns)} kolom)")
        print(f"Tambahkan sheet ini ke EP workbook dengan nama {SHEET_OUT!r}, "
              f"atau jalankan ulang dengan --into.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
