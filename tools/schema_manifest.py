# [F1] dipindah dari cluster_siteref_toolkit/tools/schema_manifest.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
schema_manifest.py — peta cakupan kolom output terhadap katalog indikator PMOWS

MASALAH YANG DIPECAHKAN
-----------------------
HEADERS_4G punya 81 kolom, tapi tidak semuanya punya sumber di setiap
teknologi. Sebagian kolom SELALU kosong untuk XL, sebagian SELALU kosong
untuk SF, dan — yang paling berbahaya — sebagian diisi nilai karangan
(konstanta 1) oleh gRawDataTools sehingga terbaca sebagai "100% sempurna"
alih-alih "tidak ada data".

golden_master.py tidak bisa menangkap ini: dia membekukan perilaku sekarang,
termasuk kolom palsunya, lalu melaporkan PASS selamanya.

Skrip ini membandingkan HEADERS_4G / header 2G terhadap katalog indikator
resmi PMOWS ("Mapping Relationship of Indicators_1.csv" di dalam tiap zip
export), sehingga status tiap kolom diketahui dari SUMBERNYA, bukan ditebak
dari sampel data.

PEMAKAIAN
---------
    py schema_manifest.py --catalog-dir ./pmows_zips --app app_gui.py
    py schema_manifest.py --catalog-dir ./pmows_zips --app app_gui.py \
                          --out-csv manifest.csv --out-json manifest.json

--catalog-dir boleh berisi file .zip apa adanya (tidak perlu diekstrak) atau
folder hasil ekstrak. Nama file dikenali lewat kata kunci: 4G_FDD_SF, 4G_FDD,
2G_Cell, 5G.

KELUARAN
--------
manifest.csv   dibaca manusia — satu baris per kolom output
manifest.json  dibaca golden_master.py sebagai pemeriksaan pelengkap

STATUS PER KOLOM
----------------
  ok            punya indikator sumber di katalog teknologi ini
  ok_variant    cocok setelah normalisasi satuan/spasi (mis. '(%)' )
  unlisted      data nyata & bervariasi, tapi namanya tidak ada di katalog
                -> perlu dirapikan, tapi TIDAK berbahaya
  derived       dihitung app (Date, Hour) atau kolom dimensi MO
  absent        tidak ada di katalog — WAJAR kosong
  fabricated    tidak ada di katalog TAPI terisi nilai di file nyata
                -> inilah yang berbahaya; nilai karangan
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import sys
import zipfile
from pathlib import Path

import pandas as pd

# Kolom yang memang dihitung app, bukan ditarik dari PMOWS.
DERIVED = {'Date', 'Hour'}
# Kolom kunci/dimensi: atribut MO, bukan indikator — tidak berada di katalog
# indikator dan itu normal.
DIMENSION_HINTS = ('MOEntity', 'Time', 'TowerID', 'VENDOR', 'Band',
                   ')Operator', ')System', ')TxRxMode', ')Vendor', ')BAND',
                   ')MSC', 'MO Entity')


# ---------------------------------------------------------------------------
# Membaca katalog
# ---------------------------------------------------------------------------

def _read_indicator_csv(raw: bytes) -> set[str]:
    df = pd.read_csv(io.BytesIO(raw))
    col = next((c for c in df.columns if c.strip().lower() == 'indicator name'), None)
    if col is None:
        return set()
    return {str(v).strip() for v in df[col].dropna()}


def load_catalogs(catalog_dir: Path) -> dict[str, set[str]]:
    """Kumpulkan nama indikator per teknologi dari zip/folder export PMOWS.

    Kunci hasil: '4G_SF', '4G_XL', '2G', '5G'.
    Urutan pengecekan penting — '4G_FDD_SF' harus diperiksa SEBELUM '4G_FDD',
    kalau tidak file SF akan ikut terhitung sebagai XL.
    """
    rules = [('4G_SF', ('4G_FDD_SF', '4G FDD SF', '4G_FDD_SF_')),
             ('4G_XL', ('4G_FDD',)),
             ('2G',    ('2G_CELL', '2G CELL')),
             ('5G',    ('5G',))]

    out: dict[str, set[str]] = {}
    files = sorted(catalog_dir.rglob('*'))
    for f in files:
        if not f.is_file():
            continue
        upper = f.name.upper()
        tech = next((t for t, kws in rules if any(k.upper() in upper for k in kws)), None)
        if tech is None:
            continue
        try:
            if f.suffix.lower() == '.zip':
                with zipfile.ZipFile(f) as z:
                    for inner in z.namelist():
                        if 'indicator' in inner.lower() and inner.lower().endswith('.csv'):
                            out.setdefault(tech, set()).update(_read_indicator_csv(z.read(inner)))
            elif f.suffix.lower() == '.csv' and 'indicator' in f.name.lower():
                out.setdefault(tech, set()).update(_read_indicator_csv(f.read_bytes()))
        except Exception as e:
            print(f"  [lewati] {f.name}: {e}", file=sys.stderr)
    return out


# ---------------------------------------------------------------------------
# Membaca definisi kolom dari app_gui.py
# ---------------------------------------------------------------------------

def load_app_defs(app_path: Path) -> dict:
    """Ambil HEADERS_4G dan kedua peta rename tanpa mengimpor modulnya.

    Impor penuh akan menyeret tkinter dan membuat direktori; kita hanya butuh
    beberapa literal, jadi cukup diekstrak lewat regex + exec terbatas.
    """
    src = app_path.read_text(encoding='utf-8')
    ns: dict = {}
    for name in ('RENAME_COLS_4G_SF', 'RENAME_COLS_4G'):
        m = re.search(rf'^{name} = \{{.*?^\}}', src, re.S | re.M)
        if m:
            exec(m.group(0), ns)
        else:
            ns[name] = {}
    m = re.search(r'^HEADERS_4G = \[.*?^\]', src, re.S | re.M)
    if not m:
        raise SystemExit("HEADERS_4G tidak ditemukan di " + str(app_path))
    exec(m.group(0), ns)
    return {'HEADERS_4G': ns['HEADERS_4G'],
            'SF_MAP': ns['RENAME_COLS_4G_SF'],
            'XL_MAP': ns['RENAME_COLS_4G']}


# ---------------------------------------------------------------------------
# Analisis
# ---------------------------------------------------------------------------

def _is_dimension(col: str) -> bool:
    return any(h in col for h in DIMENSION_HINTS)


def _norm(s: str) -> str:
    """Normalisasi nama indikator untuk pencocokan varian.

    Katalog PMOWS dan header ekspor sering berbeda hanya pada satuan atau
    spasi: '4G_NAV_KPI' vs '4G_NAV_KPI(%)', 'UL RSSI_Num' vs
    'UL RSSI_Num(dBm)'. Tanpa normalisasi, varian seperti ini salah
    ditandai sebagai kolom karangan.
    """
    s = re.sub(r'\((?:%|#|dBm|db|erl|gb)\)', '', str(s), flags=re.I)
    s = re.sub(r'[^a-z0-9]+', '', s.lower())
    return s


def _sources_for(col: str, rename_map: dict) -> list[str]:
    """Nama-nama sumber yang bisa menghasilkan kolom output ini.

    Kalau kolom tidak ada di peta rename, teknologi tersebut diasumsikan
    memakai nama yang sama.
    """
    srcs = [s for s, d in rename_map.items() if d == col]
    return srcs or [col]


def classify(col: str, catalog: set[str], rename_map: dict,
             observed: pd.DataFrame | None) -> tuple[str, str]:
    """Kembalikan (status, catatan) untuk satu kolom pada satu teknologi."""
    if col in DERIVED:
        return 'derived', 'dihitung app dari Time'
    if _is_dimension(col):
        return 'derived', 'kolom dimensi/atribut MO, bukan indikator'

    srcs = _sources_for(col, rename_map)
    hit = [s for s in srcs if s in catalog]
    if hit:
        return 'ok', f"sumber: {hit[0]}"

    # Cocokkan varian nama (beda satuan/spasi/kapital) sebelum menuduh.
    cat_norm = {_norm(c): c for c in catalog}
    for s_ in srcs:
        alt = cat_norm.get(_norm(s_))
        if alt:
            return 'ok_variant', f"varian nama: '{s_}' ~ katalog '{alt}'"

    # Tidak ada di katalog. Apakah tetap terisi di file nyata?
    if observed is not None:
        for s in srcs:
            if s in observed.columns:
                nunique = observed[s].dropna().nunique()
                nfill = int(observed[s].notna().sum())
                if nfill > 0 and nunique == 1:
                    val = observed[s].dropna().iloc[0]
                    return 'fabricated', (f"'{s}' terisi {nfill} baris dengan "
                                          f"SATU nilai konstan = {val!r} "
                                          f"— tidak ada di katalog")
                if nfill > 0:
                    return 'unlisted', (f"'{s}' terisi {nfill} baris, "
                                        f"{nunique} nilai unik — data nyata, "
                                        f"tapi nama tidak ada di katalog")
    return 'absent', f"tidak ada di katalog (dicari: {', '.join(srcs)})"


def build_manifest(defs: dict, catalogs: dict, samples: dict) -> list[dict]:
    rows = []
    for col in defs['HEADERS_4G']:
        rec = {'tech_group': '4G', 'column': col}
        for tech, rmap in (('4G_XL', defs['XL_MAP']), ('4G_SF', defs['SF_MAP'])):
            cat = catalogs.get(tech, set())
            st, note = (('unknown', 'katalog tidak tersedia') if not cat
                        else classify(col, cat, rmap, samples.get(tech)))
            rec[f'{tech}_status'] = st
            rec[f'{tech}_note'] = note
        rows.append(rec)
    return rows


# ---------------------------------------------------------------------------

def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[1])
    ap.add_argument('--catalog-dir', required=True,
                    help='folder berisi zip export PMOWS (atau hasil ekstraknya)')
    ap.add_argument('--app', default='app_gui.py', help='path ke app_gui.py')
    ap.add_argument('--sample-xl', help='opsional: satu CSV 4G XL nyata')
    ap.add_argument('--sample-sf', help='opsional: satu CSV 4G SF nyata')
    ap.add_argument('--out-csv', default='schema_manifest.csv')
    ap.add_argument('--out-json', default='schema_manifest.json')
    a = ap.parse_args(argv)

    print("Membaca katalog PMOWS ...")
    catalogs = load_catalogs(Path(a.catalog_dir))
    for k, v in sorted(catalogs.items()):
        print(f"  {k:<6} {len(v):>4} indikator")
    if not catalogs:
        raise SystemExit("Tidak ada katalog terbaca — cek --catalog-dir")

    defs = load_app_defs(Path(a.app))
    print(f"HEADERS_4G: {len(defs['HEADERS_4G'])} kolom")

    samples = {}
    for tech, path in (('4G_XL', a.sample_xl), ('4G_SF', a.sample_sf)):
        if path:
            samples[tech] = pd.read_csv(path, low_memory=False)
            print(f"  sampel {tech}: {len(samples[tech]):,} baris")

    rows = build_manifest(defs, catalogs, samples)

    with open(a.out_csv, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader(); w.writerows(rows)

    summary = {}
    for tech in ('4G_XL', '4G_SF'):
        c = {}
        for r in rows:
            c[r[f'{tech}_status']] = c.get(r[f'{tech}_status'], 0) + 1
        summary[tech] = c

    with open(a.out_json, 'w', encoding='utf-8') as f:
        json.dump({'summary': summary, 'columns': rows}, f,
                  indent=2, ensure_ascii=False)

    print("\nRingkasan:")
    for tech, c in summary.items():
        print(f"  {tech}: " + ', '.join(f"{k}={v}" for k, v in sorted(c.items())))
    fab = [r['column'] for r in rows if r.get('4G_SF_status') == 'fabricated']
    if fab:
        print(f"\n  KOLOM FABRIKASI di SF ({len(fab)}):")
        for c in fab:
            print(f"    {c}")
    print(f"\nDitulis: {a.out_csv}, {a.out_json}")


if __name__ == '__main__':
    main()
