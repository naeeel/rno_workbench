# [F1] dipindah dari cluster_siteref_toolkit/siteref_check.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
siteref_check.py — apakah hasil build siteref ini benar?

Menjawab pertanyaan "apakah output ini tepat?" tanpa perlu membandingkan
manual. Memeriksa satu file safe_siteref_cell_level.csv terhadap invarian
yang diturunkan dari diagnosis nyata, lalu memberi vonis LULUS / GAGAL per
pemeriksaan.

KENAPA INI PERLU
----------------
Builder selesai dengan "DONE" walaupun separuh sumbernya tidak terbaca.
Peringatan yang penting tenggelam di antara puluhan baris log, dan
qc_report.xlsx harus dibuka manual. Akibatnya sebuah build bisa dianggap
berhasil padahal sheet Sequence tidak pernah terbaca dan seluruh 2G GCell
hilang.

Pemeriksa ini mengubah hal itu jadi satu perintah dengan exit code:
0 = lulus semua, 1 = ada yang gagal. Bisa dipakai manual, bisa dirangkai ke
skrip build.

PEMAKAIAN
---------
    py siteref_check.py --siteref out/final/safe_siteref_cell_level.csv

    # bandingkan juga dengan siteref acuan yang sudah terbukti benar
    py siteref_check.py --siteref out/final/safe_siteref_cell_level.csv \\
                        --reference "Complete Site Ref ... Karawang.xlsx" \\
                        --ref-sheet "Site Reference"

    # batasi ke satu area saat acuan hanya mencakup sebagian
    py siteref_check.py --siteref ... --reference ... --cluster-contains Karawang
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd

CANON_CLUSTER = re.compile(r"^H_\d{2}\.\d{2}_CL\d+_")

EXPECTED_SOURCES = ("2G_EP", "2G_GCELL", "4G_EP", "4G_GCELL")

# Field yang HANYA bisa diisi sheet Sequence. Kalau semuanya nol, sheet itu
# tidak terbaca — dan itu akar dari sebagian besar selisih yang pernah
# ditemukan.
SEQUENCE_FIELDS = ("keep_drop", "site_id_xl", "mocn_datetime")

results: list[tuple[str, bool, str]] = []


def check(name, ok, detail=""):
    results.append((name, ok, detail))
    mark = "LULUS" if ok else "GAGAL"
    print(f"  [{mark}] {name}")
    if detail:
        for line in str(detail).split("\n"):
            print(f"          {line}")


def pct(n, d):
    return (n / d * 100) if d else 0.0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--siteref", required=True)
    ap.add_argument("--reference", help="workbook siteref acuan (opsional)")
    ap.add_argument("--ref-sheet", default="Site Reference")
    ap.add_argument("--cluster-contains",
                    help="bandingkan hanya cluster yang memuat teks ini")
    a = ap.parse_args(argv)

    p = Path(a.siteref)
    if not p.is_file():
        raise SystemExit(f"Tidak ada: {p}")
    df = pd.read_csv(p, dtype=str, low_memory=False).fillna("")
    n = len(df)
    print(f"\nSiteRef : {p.name}")
    print(f"Baris   : {n:,}   Kolom: {len(df.columns)}\n")
    print("=" * 70)

    # ── 1. Kelengkapan sumber ───────────────────────────────────────────
    present = set(df["source_type"].unique()) if "source_type" in df else set()
    missing = [s for s in EXPECTED_SOURCES if s not in present]
    counts = df["source_type"].value_counts().to_dict() if "source_type" in df else {}
    check("Keempat source_type hadir", not missing,
          (f"hilang: {', '.join(missing)}\n"
           f"ada   : {counts}\n"
           "Sumber yang hilang biasanya berarti seluruh barisnya terbuang "
           "cluster filter karena cluster-nya kosong."
           ) if missing else f"{counts}")

    # ── 2. Sheet Sequence terbaca ───────────────────────────────────────
    fills = {c: (df[c].str.strip() != "").sum() for c in SEQUENCE_FIELDS
             if c in df.columns}
    seq_ok = any(v > 0 for v in fills.values())
    check("Sheet Sequence terbaca", seq_ok,
          "\n".join(f"{c:<16} terisi {v:,}/{n:,} ({pct(v,n):.1f}%)"
                    for c, v in fills.items())
          + ("\nKetiganya nol -> sheet Sequence tidak pernah terbaca. "
             "Periksa apakah EP workbook memuat sheet setara 'JaboSeq'."
             if not seq_ok else
             "\nCatatan: mocn_datetime 0% adalah WAJAR bila sheet Sequence "
             "dibangun dari Rinjani — file itu tidak punya kolom tanggal "
             "cutover MOCN. Sumbernya harus dari tempat lain."))

    # ── 3. cakupan operator ─────────────────────────────────────────────
    # Versi pertama menguji ASAL operator (harus dari Sequence). Itu keliru:
    # builder memang memprioritaskan asal file untuk baris GCell, jadi
    # operator dari Sequence tidak akan pernah menang di sana. Yang benar-benar
    # penting adalah berapa baris yang operatornya KOSONG.
    if "operator" in df.columns:
        blank = (df["operator"].str.strip() == "").sum()
        detail = [f"kosong {blank:,} dari {n:,} ({pct(blank, n):.1f}%)"]
        if "operator_source" in df.columns:
            detail.append("asal: " + str(
                df["operator_source"].replace("", "(kosong)")
                .value_counts().head(4).to_dict()))
        if blank and "source_type" in df.columns:
            per = df[df["operator"].str.strip() == ""]["source_type"].value_counts()
            detail.append("yang kosong, per sumber: " + str(per.to_dict()))
            detail.append("Sumber yang seluruh barisnya kosong berarti file itu "
                          "memang tidak punya kolom operator — bukan kegagalan "
                          "enrichment.")
        check("Operator terisi", blank == 0, "\n".join(detail))

    # ── 4. Cluster kanonikal ────────────────────────────────────────────
    if "cluster" in df.columns:
        blank = (df["cluster"].str.strip() == "").sum()
        noncanon = sum(1 for c in df["cluster"]
                       if c.strip() and not CANON_CLUSTER.match(c.strip()))
        check("Cluster terisi & kanonikal", blank == 0 and noncanon == 0,
              f"kosong {blank:,} | tidak kanonikal {noncanon:,} dari {n:,}")

    # ── 5. MOEntity tidak kosong ────────────────────────────────────────
    if "moentity_primary" in df.columns:
        blank = (df["moentity_primary"].str.strip() == "").sum()
        check("Semua baris punya MOEntity", blank == 0,
              f"{blank:,} baris tanpa moentity_primary"
              + ("\nBaris tanpa MOEntity tidak bisa di-lookup sama sekali."
                 if blank else ""))

    # ── 6. Alias SF ─────────────────────────────────────────────────────
    if {"operator", "moentity_alias_1"} <= set(df.columns):
        sf = df[df["operator"].str.upper() == "SF"]
        if len(sf):
            a1 = (sf["moentity_alias_1"].str.strip() != "").sum()
            a2 = ((sf["moentity_alias_2"].str.strip() != "").sum()
                  if "moentity_alias_2" in df.columns else 0)
            check("Sel SF punya alias varian nama", a1 > 0,
                  f"SF {len(sf):,} baris | alias_1 {a1:,} | alias_2 {a2:,}\n"
                  "Satu tower ZTE bisa punya 2-3 varian nama. alias_2 yang "
                  "selalu nol berarti varian ketiga tidak terwakili.")

    # ── 7. Duplikasi MOEntity ───────────────────────────────────────────
    if "moentity_primary" in df.columns:
        nb = df[df["moentity_primary"].str.strip() != ""]
        dup = len(nb) - nb["moentity_primary"].nunique()
        check("Tidak ada MOEntity ganda", dup == 0,
              f"{dup:,} baris duplikat dari {len(nb):,}")

    # ── 8. Bandingkan dengan acuan ──────────────────────────────────────
    if a.reference:
        rp = Path(a.reference)
        if not rp.is_file():
            check("Perbandingan dengan acuan", False, f"tidak ada: {rp}")
        else:
            ref = pd.read_excel(rp, sheet_name=a.ref_sheet, dtype=str).fillna("")
            sub = df
            if a.cluster_contains and "cluster" in df.columns:
                sub = df[df["cluster"].str.contains(a.cluster_contains,
                                                    case=False, na=False)]
            print("\n" + "=" * 70)
            print(f"  Acuan  : {rp.name} [{a.ref_sheet}]  {len(ref):,} baris")
            print(f"  Hasil  : {len(sub):,} baris"
                  + (f" (cluster memuat '{a.cluster_contains}')"
                     if a.cluster_contains else ""))
            if "Source" in ref.columns and "source_type" in sub.columns:
                m = {"4G Gcell": "4G_GCELL", "2G Gcell": "2G_GCELL",
                     "4G EP": "4G_EP", "2G EP": "2G_EP"}
                rc = ref["Source"].value_counts()
                sc = sub["source_type"].value_counts()
                print(f"\n  {'sumber':<12}{'acuan':>9}{'hasil':>9}{'selisih':>10}")
                for k, v in m.items():
                    r_, s_ = int(rc.get(k, 0)), int(sc.get(v, 0))
                    print(f"  {k:<12}{r_:>9,}{s_:>9,}{s_-r_:>+10,}")
                print(f"  {'TOTAL':<12}{len(ref):>9,}{len(sub):>9,}"
                      f"{len(sub)-len(ref):>+10,}")
            check("Jumlah baris cocok dengan acuan", len(sub) == len(ref),
                  f"selisih {len(sub)-len(ref):+,}")

    # ── Vonis ───────────────────────────────────────────────────────────
    print("\n" + "=" * 70)
    gagal = [nm for nm, ok, _ in results if not ok]
    if gagal:
        print(f"HASIL: {len(gagal)} dari {len(results)} pemeriksaan GAGAL")
        for g in gagal:
            print(f"  - {g}")
        print("\nSiteref ini BELUM benar. Perbaiki input lebih dulu, "
              "bukan kodenya.")
        return 1
    print(f"HASIL: semua {len(results)} pemeriksaan LULUS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
