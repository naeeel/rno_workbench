# [F1] dipindah dari cluster_siteref_toolkit/prs_4g_generator.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
prs_4g_generator.py — generator Input PRS untuk 4G

Kembaran 4G dari alur "Generate Input PRS 5G" yang sudah ada di app_gui.py.
Logikanya sengaja dibuat sama persis; yang berbeda hanya konstanta template.

PERBEDAAN 4G vs 5G — hanya empat baris
--------------------------------------
                        5G                    4G
  NE Type Name          5GBTS                 4GBTS
  Object Type Name      NR Cell               LTE Cell
  kolom A               gNodeB Name(*)        eNodeB Name(*)
  kolom B               NR Cell ID(*)         LocalCell Id(*)

Selebihnya identik, termasuk kunci pencocokannya. Nama NE di kedua teknologi
memakai bentuk tiga bagian yang dipisah '#':

    XCH_5424806N23_5G_LODAN_RAYA # JAW-JK-TJP-2192 # MC      (5G)
    5443849N23_5G_MABES_HANKAMI  # JAW-JK-CKG-0246 # MC      (4G)
                                   └── site code = format Tower ID

Segmen tengah itulah kunci join ke siteref, diambil dengan regex #([^#]+)#
— sama seperti PRS_SITE_CODE_RE di app_gui.py.

BENTUK KELUARAN
---------------
Template PRS hanya butuh DUA kolom, yaitu yang bertanda (*). Ekspor Object
Tree boleh punya 14 kolom (seperti sisi 5G), tapi yang disetor kembali ke
PMOWS tetap dua. Persis seperti prs_write_input_prs_xlsx() sekarang.

    A1 NE Type Name        B1 4GBTS
    A2 Object Type Name    B2 LTE Cell
    A3 eNodeB Name(*)      B3 LocalCell Id(*)
    A4+ pasangan (nama eNodeB, LocalCell Id)

PEMAKAIAN
---------
    py prs_4g_generator.py --master "4GBTS@LTE Cell.csv" \
                           --siteref safe_siteref_cell_level.csv \
                           --cluster H_32.15_CL03_Karawang \
                           --out-dir out

    # atau daftar site langsung, tanpa siteref
    py prs_4g_generator.py --master "..." --sites JAW-JK-CKG-0246,JAW-JB-KWG-1011

    # batasi jumlah baris per file (kalau PMOWS menolak input besar)
    py prs_4g_generator.py ... --chunk 64

CATATAN SOAL FILE MASTER
------------------------
Sisi 5G membaca 5GBTS@NR Cell.csv yang pernah terukur 285 MB. Padanan 4G-nya
berpotensi lebih besar lagi. Karena itu file master di sini dibaca
BARIS-PER-BARIS lewat modul csv, tidak pernah dimuat penuh ke memori — sama
alasannya dengan catatan silent-hang di prs_load_master_nrcell().
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from datetime import datetime
from pathlib import Path

# ── Konstanta template 4G ───────────────────────────────────────────────────
NE_TYPE_NAME     = "4GBTS"
OBJECT_TYPE_NAME = "LTE Cell"
COL_ENB_NAME     = "eNodeB Name(*)"
COL_LOCALCELL_ID = "LocalCell Id(*)"

SITE_CODE_RE = re.compile(r"#([^#]+)#")     # sama dengan PRS_SITE_CODE_RE

# Prefix Object Group yang perlu dilepas saat pencocokan longgar.
# Daftar 5G dipertahankan dan ditambah varian 4G; melepas prefix yang tidak
# ada tidak berbahaya, sedangkan melewatkan satu berarti site tidak ketemu.
STRIP_PREFIXES = ["All_Cluster_5G_", "All_City_5G_", "Batch_3_HTI_",
                  "All_Cluster_4G_", "All_City_4G_", "XCH_"]


def log(msg=""):
    print(msg, flush=True)


def norm(s) -> str:
    return str(s).strip().lower()


def strip_og_prefix(name: str) -> str:
    nl = name.lower()
    for p in STRIP_PREFIXES:
        if nl.startswith(p.lower()):
            return name[len(p):]
    return name


def extract_site_code(ne_name: str):
    m = SITE_CODE_RE.search(ne_name or "")
    return m.group(1) if m else None


def clean_cell_id(v) -> str:
    """LocalCell Id harus bilangan bulat.

    Siteref menyimpannya sebagai float ('1.0', '134.0') karena pandas
    menaikkan kolom bernilai kosong menjadi float. Menulis '1.0' ke template
    PMOWS akan ditolak, dan itu jenis kegagalan yang baru ketahuan setelah
    file disetor.
    """
    s = str(v).strip()
    if not s:
        return ""
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
    except ValueError:
        pass
    return s


# ════════════════════════════════════════════════════════════════════════════
#  Baca master export 4G
# ════════════════════════════════════════════════════════════════════════════

def load_master(path: Path, log_fn=log):
    """Baca ekspor Object Tree 4G.

    Bentuknya: 2 baris metadata, baris ke-3 header, baris ke-4 dan seterusnya
    data. Nama kolom dicari berdasarkan ISI, bukan posisi — sisi 5G punya 14
    kolom sementara contoh 4G hanya 2, dan urutannya bisa berubah antar
    ekspor.
    """
    recs, skipped = [], 0
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        rd = csv.reader(f)
        # Baris header dicari berdasarkan ISI, bukan posisi tetap.
        # Ekspor Object Tree menaruhnya di baris 3 (2 baris metadata di atas),
        # sedangkan ekspor PRS Huawei punya 6 baris preamble. Mengunci ke
        # baris 3 akan diam-diam salah baca pada bentuk yang kedua.
        HEADER_HINTS = ("enodeb name", "gnodeb name", "ne name")
        rows_meta, header = [], None
        for _ in range(20):
            try:
                row = next(rd)
            except StopIteration:
                break
            cells = [str(c).strip() for c in row]
            if any(any(h in c.lower() for h in HEADER_HINTS) for c in cells):
                header = cells
                break
            rows_meta.append(cells)
        if header is None:
            raise SystemExit(
                f"{path.name}: baris header tidak ketemu dalam 20 baris "
                f"pertama. Dicari kolom yang memuat salah satu dari "
                f"{HEADER_HINTS}.")

        meta = " | ".join(",".join(r) for r in rows_meta if any(r))
        log_fn(f"  preamble : {len(rows_meta)} baris | {meta[:100]}")
        log_fn(f"  header   : {header}")

        def find(*cands):
            for i, h in enumerate(header):
                hl = h.lower().replace(" ", "")
                for c in cands:
                    if c.lower().replace(" ", "") in hl:
                        return i
            return None

        i_name = find("eNodeB Name", "gNodeB Name", "NE Name")
        i_cell = find("LocalCell Id", "Local Cell Id", "NR Cell ID", "Cell ID")
        if i_name is None or i_cell is None:
            raise SystemExit(
                f"{path.name}: kolom wajib tidak ketemu.\n"
                f"  header terbaca : {header}\n"
                f"  dicari         : eNodeB Name(*) dan LocalCell Id(*)")

        for row in rd:
            # Ekspor PRS diakhiri baris "Total N Records" — bukan data.
            if row and len(row) < 2 and "total" in str(row[0]).lower():
                continue
            if len(row) <= max(i_name, i_cell):
                skipped += 1
                continue
            name = str(row[i_name]).strip()
            if name.lower().startswith("total ") and "record" in name.lower():
                continue
            cid = clean_cell_id(row[i_cell])
            if not name or not cid:
                skipped += 1
                continue
            recs.append({"ne_name": name,
                         "cell_id": cid,
                         "site_code": extract_site_code(name)})
    log_fn(f"  terbaca  : {len(recs):,} baris"
           + (f" ({skipped:,} dilewati)" if skipped else ""))
    no_sc = sum(1 for r in recs if not r["site_code"])
    if no_sc:
        log_fn(f"  [WARN] {no_sc:,} baris tanpa site code — nama NE-nya tidak "
               f"berbentuk <nama>#<site>#<suffix>, jadi hanya bisa dicocokkan "
               f"lewat nama eNodeB persis.")
    return recs


# ════════════════════════════════════════════════════════════════════════════
#  Ambil daftar site dari siteref
# ════════════════════════════════════════════════════════════════════════════

def sites_from_siteref(path: Path, cluster: str | None, log_fn=log):
    """Kumpulkan site code dari safe_siteref_cell_level.csv.

    Mengembalikan (site_codes, info). Site code di siteref berada di
    tower_id / site_id_xl — keduanya berformat JAW-XX-XXX-NNNN, sama dengan
    segmen tengah nama eNodeB.
    """
    import pandas as pd
    df = pd.read_csv(path, dtype=str, low_memory=False).fillna("")
    info = {"rows_total": len(df)}

    if cluster:
        want = cluster.strip().lower()
        col = "cluster" if "cluster" in df.columns else None
        if col is None:
            raise SystemExit("siteref tidak punya kolom 'cluster'.")
        sub = df[df[col].str.strip().str.lower() == want]
        if sub.empty:      # cocokkan longgar kalau persis tidak ketemu
            sub = df[df[col].str.lower().str.contains(want, na=False, regex=False)]
        info["cluster"] = cluster
        info["rows_cluster"] = len(sub)
        if sub.empty:
            avail = sorted({c for c in df[col] if c.strip()})[:12]
            raise SystemExit(f"Cluster {cluster!r} tidak ada di siteref.\n"
                             f"  tersedia (12 pertama): {avail}")
        df = sub

    # Hanya baris 4G yang relevan untuk template LTE Cell.
    if "tech" in df.columns:
        before = len(df)
        df = df[df["tech"].str.upper().str.strip() == "4G"]
        info["rows_4g"] = len(df)
        log_fn(f"  filter tech=4G : {before:,} -> {len(df):,} baris")

    codes = set()
    for col in ("tower_id", "site_id_xl", "site_id"):
        if col in df.columns:
            codes |= {v.strip() for v in df[col] if v.strip()}
    info["site_codes"] = len(codes)
    return sorted(codes), info


# ════════════════════════════════════════════════════════════════════════════
#  Cocokkan
# ════════════════════════════════════════════════════════════════════════════

def match(recs, site_codes, ne_names):
    sc = {norm(s) for s in site_codes}
    nn = {norm(n) for n in ne_names}
    nn_stripped = {norm(strip_og_prefix(n)) for n in ne_names}

    matched, found_sc, found_nn = set(), set(), set()
    per_site = {}
    for r in recs:
        n = r["ne_name"]
        nl = norm(n)
        by_sc = r["site_code"] and norm(r["site_code"]) in sc
        by_nn = nl in nn or norm(strip_og_prefix(n)) in nn_stripped
        if by_sc or by_nn:
            matched.add((n, r["cell_id"]))
        if by_sc:
            found_sc.add(norm(r["site_code"]))
            per_site.setdefault(r["site_code"], set()).add(n)
        if by_nn:
            found_nn.add(nl)

    rows = sorted(matched, key=lambda x: (x[0], int(x[1]) if x[1].isdigit() else 0))
    return rows, {
        "input_site_codes": len(site_codes),
        "input_ne_names": len(ne_names),
        "not_found_site_codes": [s for s in site_codes if norm(s) not in found_sc],
        "ne_per_site_code": {k: sorted(v) for k, v in per_site.items()},
        "matched_rows": len(rows),
        "unique_ne": len({n for n, _ in rows}),
    }


# ════════════════════════════════════════════════════════════════════════════
#  Tulis
# ════════════════════════════════════════════════════════════════════════════

def write_xlsx(rows, out_path: Path, sheet_name="Input PRS 4G"):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws["A1"], ws["B1"] = "NE Type Name", NE_TYPE_NAME
    ws["A2"], ws["B2"] = "Object Type Name", OBJECT_TYPE_NAME
    ws["A3"], ws["B3"] = COL_ENB_NAME, COL_LOCALCELL_ID
    for i, (name, cid) in enumerate(rows, start=4):
        ws.cell(row=i, column=1, value=name)
        ws.cell(row=i, column=2, value=cid)
    ws.column_dimensions["A"].width = 72
    ws.column_dimensions["B"].width = 16
    wb.save(out_path)


def write_csv(rows, out_path: Path):
    """Varian CSV, meniru bentuk ekspor asli (tanpa kutip, seperti file 4G)."""
    with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, quoting=csv.QUOTE_MINIMAL)
        w.writerow(["NE Type Name", NE_TYPE_NAME])
        w.writerow(["Object Type Name", OBJECT_TYPE_NAME])
        w.writerow([COL_ENB_NAME, COL_LOCALCELL_ID])
        w.writerows(rows)


def write_report(report, out_path: Path, master, siteref, cluster, outs):
    L, sep, dash = [], "=" * 78, "-" * 78
    L += [sep, "GENERATE INPUT PRS 4G — DOKUMENTASI RUN", sep, ""]
    L += [f"Waktu     : {datetime.now():%Y-%m-%d %H:%M:%S}",
          f"Master    : {master}",
          f"SiteRef   : {siteref or '-'}",
          f"Cluster   : {cluster or '-'}", ""]
    L += ["1. HASIL", dash,
          f"Site code diminta   : {report['input_site_codes']:,}",
          f"Nama eNodeB diminta : {report['input_ne_names']:,}",
          f"Baris cocok         : {report['matched_rows']:,}",
          f"eNodeB unik         : {report['unique_ne']:,}", ""]
    nf = report["not_found_site_codes"]
    L += ["2. SITE CODE TIDAK DITEMUKAN DI MASTER", dash]
    if nf:
        L.append(f"{len(nf):,} site tidak punya satu pun baris di master.")
        L.append("Periksa apakah master sudah mencakup cluster ini, atau "
                 "apakah site memang belum on-air.")
        L += [f"  {s}" for s in nf[:80]]
        if len(nf) > 80:
            L.append(f"  ... dan {len(nf)-80} lagi")
    else:
        L.append("Tidak ada — semua site ketemu.")
    L += ["", "3. FILE KELUARAN", dash] + [f"  {o}" for o in outs]
    out_path.write_text("\n".join(L), encoding="utf-8")


# ════════════════════════════════════════════════════════════════════════════

def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--master", required=True,
                    help="ekspor Object Tree 4G (mis. '4GBTS@LTE Cell.csv')")
    ap.add_argument("--siteref", help="safe_siteref_cell_level.csv")
    ap.add_argument("--cluster", help="batasi ke satu cluster dari siteref")
    ap.add_argument("--sites", help="daftar site code, dipisah koma "
                                    "(alternatif --siteref)")
    ap.add_argument("--ne-names", help="daftar nama eNodeB persis, dipisah koma")
    ap.add_argument("--out-dir", default="out_prs_4g")
    ap.add_argument("--chunk", type=int, default=0,
                    help="pecah keluaran per N baris (0 = tanpa pecah)")
    ap.add_argument("--also-csv", action="store_true",
                    help="tulis juga varian .csv selain .xlsx")
    a = ap.parse_args(argv)

    master = Path(a.master)
    if not master.is_file():
        raise SystemExit(f"Master tidak ada: {master}")

    log(f"Membaca master 4G: {master.name}")
    recs = load_master(master)

    site_codes, ne_names = [], []
    if a.sites:
        site_codes = [s.strip() for s in a.sites.split(",") if s.strip()]
    if a.ne_names:
        ne_names = [s.strip() for s in a.ne_names.split(",") if s.strip()]
    if a.siteref:
        log(f"\nMembaca siteref: {Path(a.siteref).name}")
        codes, info = sites_from_siteref(Path(a.siteref), a.cluster)
        site_codes = sorted(set(site_codes) | set(codes))
        log(f"  site code     : {len(codes):,}")
    if not site_codes and not ne_names:
        raise SystemExit("Tidak ada masukan. Pakai --siteref, --sites, "
                         "atau --ne-names.")

    log(f"\nMencocokkan {len(site_codes):,} site code "
        f"dan {len(ne_names):,} nama eNodeB ...")
    rows, report = match(recs, site_codes, ne_names)
    log(f"  cocok        : {report['matched_rows']:,} baris, "
        f"{report['unique_ne']:,} eNodeB unik")
    if report["not_found_site_codes"]:
        log(f"  [WARN] {len(report['not_found_site_codes']):,} site code tidak "
            f"ketemu di master — lihat file laporan.")
    if not rows:
        raise SystemExit("Tidak ada baris cocok. Template tidak ditulis.")

    out_dir = Path(a.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    tag = (a.cluster or "sites").replace("/", "_").replace("\\", "_")
    for ch in '&<>"\':[]$()%+#`*;,?=^|{}':
        tag = tag.replace(ch, "")
    tag = tag.strip() or "sites"

    groups = ([rows[i:i + a.chunk] for i in range(0, len(rows), a.chunk)]
              if a.chunk and a.chunk > 0 else [rows])
    outs = []
    for i, g in enumerate(groups, 1):
        suf = f"_part{i}" if len(groups) > 1 else ""
        x = out_dir / f"Input_PRS_4G_{tag}{suf}.xlsx"
        write_xlsx(g, x)
        outs.append(str(x))
        log(f"  ditulis: {x.name}  ({len(g):,} baris)")
        if a.also_csv:
            c = out_dir / f"Input_PRS_4G_{tag}{suf}.csv"
            write_csv(g, c)
            outs.append(str(c))

    rp = out_dir / f"Rootcause_PRS_4G_{tag}.txt"
    write_report(report, rp, master, a.siteref, a.cluster, outs)
    log(f"  ditulis: {rp.name}")
    log("\nSELESAI")


if __name__ == "__main__":
    main()
