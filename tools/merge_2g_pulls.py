# [F1] dipindah dari cluster_siteref_toolkit/tools/merge_2g_pulls.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
merge_2g_pulls.py — gabungkan tarikan 2G by-MSC dan by-Cell dengan benar

MASALAH YANG DIPECAHKAN
-----------------------
Satu sel 2G bisa muncul dengan TIGA nama berbeda, dan tidak ada satu tarikan
pun yang memuat ketiganya:

    CI polos            8321          hanya ada di tarikan by-MSC
    prefiks + CI        BD57327       ada di KEDUA tarikan
    nama MOEntity penuh 2GJK_...      hanya ada di tarikan by-Cell

Diukur pada data Karawang 1 Mei - 2 Agu 2026 (Voice Traffic):

    by MSC saja      1.323   kehilangan 19,7%
    by Cell saja     1.419   kehilangan 13,8%
    gabungan         1.648

Menyambung kedua file mentah-mentah menghasilkan 2.742 — kelebihan 1.094,
karena bagian 'prefiks+CI' ada di dua-duanya. Terverifikasi: 1.974 pasangan
(Time, MOEntity) beririsan dengan nilai 100% identik.

DUA HAL YANG DILAKUKAN SKRIP INI
    1. Dedup pada (Time, MOEntity) — menghapus baris kembar antar file
    2. Petakan sel ke tower lewat SITEREF, bukan lewat kolom TowerID

Yang kedua penting: pada tarikan by-Cell, kolom TowerID hanya terisi 1.974
dari 4.324 baris (46%) karena baris bernama baru tidak punya pemetaan di
PMOWS. Siteref menutup 4.324 dari 4.324. Tanpa itu, lebih dari separuh baris
tidak bisa diagregasi ke site mana pun — persis penyebab under-report yang
tercatat di Root_Cause_Summary_MOCN_KWG §3.

KENAPA MENJUMLAHKAN NAMA LAMA DAN BARU ITU BENAR
Pada hari cutover trafik terbelah di dua nama; sesudahnya nama lama jadi 0
dan nama baru yang melapor. Nilainya saling melengkapi, bukan menduplikasi
(dari 231 pasangan hari-CI yang keduanya melapor, hanya 1 yang nilainya sama).
Jadi SUM per (hari, site) merekonstruksi timeline penuh.

PEMAKAIAN
---------
    py merge_2g_pulls.py --msc penarikan_by_msc.xlsx \\
                         --cell 20260803_2G_Daily.csv \\
                         --siteref siteref_cache.json \\
                         --out-dir out
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

from datetime import datetime

GOLDEN_EPOCH = datetime(2000, 1, 1)
KEY = ["Time", "MOEntity"]

# KPI yang dijumlahkan langsung.
SUM_COLS = ["2G_Voice Traffic Volume_KPI", "2G_Tch Traffic_KPI"]

# KPI rasio: SUM(Num) / SUM(Den), sesuai rumus agregasi di
# Root_Cause_Summary_MOCN_KWG §11. Merata-ratakan persentase per sel akan
# memberi bobot sama pada sel besar dan sel kecil — itu salah.
RATIO_PAIRS = {
    "2G_Call Setup Success Rate (%)":
        ("2G_Cell_Call Setup Success Rate_Num", "2G_Cell_Call Setup Success Rate_Den"),
    "2G_SDCCH Success Rate (%)":
        ("2G_Cell_SDCCH Success Rate_Num", "2G_Cell_SDCCH Success Rate_Den"),
    "2G_Perceive Drop Rate (%)":
        ("2G_Cell_Perceive Drop Rate_Num", "2G_Cell_Perceive Drop Rate_Den"),
}


def log(m=""):
    print(m, flush=True)


def read_any(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in (".xlsx", ".xlsm", ".xlsb"):
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path, low_memory=False, encoding="utf-8-sig")
    df.columns = [str(c).replace("\ufeff", "").replace("\xa0", " ").strip()
                  for c in df.columns]
    df["Time"] = pd.to_datetime(df["Time"], errors="coerce")
    df["MOEntity"] = df["MOEntity"].astype(str).str.strip()
    return df


def cell_id(mo: str) -> str:
    """CI — identitas sel yang bertahan melewati penggantian nama.

    2GJK_2451878L1_52821 -> 52821
    BD57327              -> 57327
    8321                 -> 8321
    """
    mo = str(mo)
    if mo.startswith("2G") and "_" in mo:
        return mo.rsplit("_", 1)[-1]
    return re.sub(r"^[A-Za-z]+", "", mo)


def load_siteref(path: Path):
    d = json.loads(Path(path).read_text(encoding="utf-8"))
    lk = d.get("lookup", d)
    mo2c = d.get("mo_to_cluster", {})
    return lk, mo2c


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--msc", required=True, help="tarikan by-MSC (.xlsx/.csv)")
    ap.add_argument("--cell", required=True, help="tarikan by-Cell (.xlsx/.csv)")
    ap.add_argument("--siteref", required=True, help="siteref_cache.json")
    ap.add_argument("--out-dir", default="out_2g_merged")
    ap.add_argument("--also-csv", action="store_true",
                    help="tulis juga level sel sebagai .csv")
    a = ap.parse_args(argv)

    msc, cell = read_any(Path(a.msc)), read_any(Path(a.cell))
    log(f"by MSC  : {len(msc):,} baris")
    log(f"by Cell : {len(cell):,} baris")

    msc["_src"], cell["_src"] = "MSC", "CELL"
    both = pd.concat([msc, cell], ignore_index=True)

    # ── dedup ───────────────────────────────────────────────────────────
    dup = both.duplicated(subset=KEY, keep=False).sum()
    before = len(both)
    merged = both.drop_duplicates(subset=KEY, keep="first").copy()
    log("\ndedup pada (Time, MOEntity):")
    log(f"  baris tersambung  : {before:,}")
    log(f"  baris kembar      : {dup // 2:,} pasangan")
    log(f"  baris hasil       : {len(merged):,}")

    # ── petakan lewat siteref ───────────────────────────────────────────
    lk, mo2c = load_siteref(Path(a.siteref))
    merged["tower"] = merged["MOEntity"].map(lambda x: (lk.get(x) or {}).get("tower"))
    merged["cluster"] = merged["MOEntity"].map(lambda x: mo2c.get(x))
    merged["CI"] = merged["MOEntity"].map(cell_id)

    kena = merged["tower"].notna().sum()
    dari_file = merged["TowerID"].notna().sum() if "TowerID" in merged else 0
    log("\npemetaan ke tower:")
    log(f"  lewat siteref     : {kena:,}/{len(merged):,} ({kena/len(merged)*100:.1f}%)")
    log(f"  kolom TowerID file: {dari_file:,}/{len(merged):,} "
        f"({dari_file/max(len(merged),1)*100:.1f}%)")
    if kena < len(merged):
        hilang = merged.loc[merged["tower"].isna(), "MOEntity"].unique()
        log(f"  [WARN] {len(hilang)} MOEntity tidak ada di siteref: "
            f"{', '.join(map(str, hilang[:8]))}"
            + (" ..." if len(hilang) > 8 else ""))

    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)

    # ── level sel ───────────────────────────────────────────────────────
    cell_lv = merged.sort_values(["Time", "tower", "MOEntity"])
    if a.also_csv:
        cell_lv.to_csv(out / "2G_merged_cell_level.csv", index=False)

    # ── agregasi per site per hari ──────────────────────────────────────
    ok = merged[merged["tower"].notna()].copy()
    agg = {c: "sum" for c in SUM_COLS if c in ok.columns}
    for num, den in RATIO_PAIRS.values():
        for c in (num, den):
            if c in ok.columns:
                agg[c] = "sum"
    site = ok.groupby(["Time", "cluster", "tower"], dropna=False).agg(agg).reset_index()
    for name, (num, den) in RATIO_PAIRS.items():
        if num in site.columns and den in site.columns:
            site[name] = (site[num] / site[den].replace(0, np.nan) * 100).round(3)


    # ── ringkas per cluster ─────────────────────────────────────────────
    VT = "2G_Voice Traffic Volume_KPI"
    if VT in ok.columns:
        cl = (ok.groupby("cluster", dropna=False)[VT].sum()
              .sort_values(ascending=False).reset_index())
        cl.columns = ["cluster", "Voice Traffic (Erl)"]
        log("\nVoice Traffic (Erl) per cluster:")
        for _, r in cl.iterrows():
            log(f"  {str(r['cluster'])[:40]:<42} {r['Voice Traffic (Erl)']:>10,.1f}")
        log(f"  {'TOTAL':<42} {cl['Voice Traffic (Erl)'].sum():>10,.1f}")
        log(f"\n  perbandingan — by MSC saja  : {msc[VT].sum():>10,.1f}")
        log(f"                 by Cell saja : {cell[VT].sum():>10,.1f}")

    # ── keluaran Excel: satu workbook, tiga sheet ───────────────────────
    per_cluster = cl if VT in ok.columns else pd.DataFrame()
    rentang = (f"{merged['Time'].min():%Y%m%d}-{merged['Time'].max():%Y%m%d}"
               if merged["Time"].notna().any() else "periode")
    xlsx = out / f"2G_Voice_Traffic_Merged_{rentang}.xlsx"

    with pd.ExcelWriter(xlsx, engine="xlsxwriter",
                        datetime_format="yyyy-mm-dd",
                        date_format="yyyy-mm-dd") as w:
        wb = w.book
        # Determinisme: tanpa ini md5 file berubah tiap tulis walau isinya sama,
        # sehingga dua hasil run tidak bisa dibandingkan.
        wb.set_properties({"created": GOLDEN_EPOCH})
        hdr = wb.add_format({"bold": True, "bg_color": "#DDEBF7",
                             "border": 1, "text_wrap": True, "valign": "top"})
        num2 = wb.add_format({"num_format": "#,##0.00"})
        num3 = wb.add_format({"num_format": "#,##0.000"})

        lembar = [("Per Cluster", per_cluster),
                  ("Per Site Per Day", site),
                  ("Cell Level", cell_lv)]
        for nama, df in lembar:
            if df is None or df.empty:
                continue
            df.to_excel(w, sheet_name=nama, index=False, startrow=1, header=False)
            ws = w.sheets[nama]
            for j, c in enumerate(df.columns):
                ws.write(0, j, str(c), hdr)
                lebar = max(len(str(c)) + 2,
                            int(df[c].astype(str).str.len().quantile(0.9) or 0) + 2)
                fmt = None
                if pd.api.types.is_numeric_dtype(df[c]):
                    fmt = num3 if "%" in str(c) else num2
                ws.set_column(j, j, min(lebar, 46), fmt)
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, len(df), len(df.columns) - 1)

    log(f"\nDitulis: {xlsx.name}")
    log("  sheet: " + ", ".join(f"{n} ({len(d):,} baris)"
                                 for n, d in lembar if d is not None and not d.empty))
    if a.also_csv and (out / "2G_merged_cell_level.csv").is_file():
        log("  plus 2G_merged_cell_level.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
