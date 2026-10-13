#!/usr/bin/env python3
"""
prs_catalog.py - Gabungkan katalog KPI/counter PRS (Huawei U2020) dari beberapa server (IP)
menjadi satu master per NE type, lalu tandai perbedaannya.

Input : file ekspor katalog PRS, baris 1 "NE type,<4GBTS|5GBTS|...>", baris 2 header
        (Function Subset ID, Function Subset Name, KPI ID, KPI Name, KPI Unit,
         Time Aggregation, Reference Time Aggregation, Object Aggregation,
         Reference Object Aggregation). IP dibaca dari nama file (..._PRS_IP_<n>.csv).
Output: PRS_KPI_Catalog_Master.xlsx
          Ringkasan        - jumlah per NE type/IP (rumus COUNTIFS)
          Master_<NE>      - satu baris per KPI ID, ketersediaan per IP + atribut per IP
          Beda_Atribut     - KPI ID sama tapi unit/agregasi berbeda antar IP
          Beda_Nama        - KPI ID sama nama beda, atau nama sama ID beda (harusnya kosong)
        prs_catalog_master.csv (format panjang, untuk dipakai script lain)

Pemakaian:
  python prs_catalog.py *_PRS_IP_*.csv --out-dir hasil
"""
from __future__ import annotations

import argparse
import io
import logging
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

log = logging.getLogger("prs_catalog")

ATTRS = ["Function Subset ID", "Function Subset Name", "KPI Unit",
         "Time Aggregation", "Reference Time Aggregation",
         "Object Aggregation", "Reference Object Aggregation"]
AGG_ATTRS = ["KPI Unit", "Time Aggregation", "Reference Time Aggregation",
             "Object Aggregation", "Reference Object Aggregation"]
IP_RE = re.compile(r"IP[_-]?(\d+)", re.I)


def read_catalog(path: Path) -> pd.DataFrame:
    lines = path.read_text(encoding="utf-8-sig", errors="replace").splitlines()
    first = lines[0].split(",")
    if first[0].strip().lower() != "ne type":
        raise ValueError(f"{path.name}: baris 1 bukan 'NE type,...'")
    ne = first[1].strip()
    m = IP_RE.search(path.name)
    ip = f"IP{m.group(1)}" if m else path.stem
    df = pd.read_csv(io.StringIO("\n".join(l for l in lines[1:] if l.strip())),
                     dtype=str, keep_default_na=False)
    df.columns = [c.strip() for c in df.columns]
    df = df.apply(lambda s: s.str.strip())
    df["NE"], df["IP"], df["Source_File"] = ne, ip, path.name
    dup = int(df["KPI ID"].duplicated().sum())
    log.info("%-60s | %s %s | %5d KPI | dup ID %d", path.name, ne, ip, len(df), dup)
    return df


def compare(long: pd.DataFrame):
    masters, attr_diff, name_diff = {}, [], []
    for ne, g in long.groupby("NE"):
        ips = sorted(g["IP"].unique(), key=lambda x: int(re.sub(r"\D", "", x) or 0))
        base = (g.sort_values("IP").groupby("KPI ID", as_index=False)
                 .agg(**{"KPI Name": ("KPI Name", "first"),
                         "Function Subset Name": ("Function Subset Name", "first"),
                         "Function Subset ID": ("Function Subset ID", "first")}))
        for ip in ips:
            s = g[g["IP"] == ip].set_index("KPI ID")
            base[f"Ada_{ip}"] = base["KPI ID"].isin(s.index).map({True: "Y", False: ""})
            for a in AGG_ATTRS:
                base[f"{a}_{ip}"] = base["KPI ID"].map(s[a])

        def status(r):
            have = [ip for ip in ips if r[f"Ada_{ip}"] == "Y"]
            return "Semua IP" if len(have) == len(ips) else "Hanya " + "+".join(have)
        base["Ketersediaan"] = base.apply(status, axis=1)

        diffcols = []
        for a in AGG_ATTRS:
            vals = base[[f"{a}_{ip}" for ip in ips]]
            differs = vals.apply(lambda r: r.dropna().nunique() > 1, axis=1)
            diffcols.append(differs.map({True: a, False: ""}))
        base["Beda_Atribut"] = pd.concat(diffcols, axis=1).apply(
            lambda r: ", ".join(x for x in r if x), axis=1)
        base.insert(0, "NE", ne)
        masters[ne] = base

        d = base[base["Beda_Atribut"] != ""].copy()
        if len(d):
            attr_diff.append(d)

        # konsistensi nama
        nm = g.groupby("KPI ID")["KPI Name"].nunique()
        for kid in nm[nm > 1].index:
            name_diff.append({"NE": ne, "Jenis": "ID sama, nama beda", "Kunci": kid,
                              "Detail": "; ".join(f"{r.IP}={r['KPI Name']}"
                                                  for _, r in g[g["KPI ID"] == kid].iterrows())})
        idn = g.groupby("KPI Name")["KPI ID"].nunique()
        for nme in idn[idn > 1].index:
            name_diff.append({"NE": ne, "Jenis": "Nama sama, ID beda", "Kunci": nme,
                              "Detail": "; ".join(f"{r.IP}={r['KPI ID']}"
                                                  for _, r in g[g["KPI Name"] == nme].iterrows())})
        log.info("%s | IP: %s | total unik %d | semua IP %d | beda atribut %d",
                 ne, ips, len(base), int((base["Ketersediaan"] == "Semua IP").sum()), len(d))
        for k, v in base["Ketersediaan"].value_counts().items():
            log.info("   %-20s %d", k, v)
    ad = pd.concat(attr_diff, ignore_index=True) if attr_diff else pd.DataFrame()
    return masters, ad, pd.DataFrame(name_diff, columns=["NE", "Jenis", "Kunci", "Detail"])


# --------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", start_color="1F3864")
HDR_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name="Arial", size=10)
WARN_FILL = PatternFill("solid", start_color="FCE4D6")
MISS_FILL = PatternFill("solid", start_color="EDEDED")


def write_sheet(wb, name, df, widths=None, warn_col=None, miss_prefix="Ada_"):
    ws = wb.create_sheet(name)
    ws.append(list(df.columns))
    for c in ws[1]:
        c.fill, c.font = HDR_FILL, HDR_FONT
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for row in df.itertuples(index=False):
        ws.append(["" if pd.isna(v) else v for v in row])
    cols = list(df.columns)
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.font = BODY_FONT
        if warn_col and r[cols.index(warn_col)].value:
            for c in r:
                c.fill = WARN_FILL
        for i, col in enumerate(cols):
            if col.startswith(miss_prefix) and r[i].value != "Y":
                r[i].fill = MISS_FILL
    for i, col in enumerate(cols, 1):
        w = (widths or {}).get(col, min(max(len(col), 10) + 2, 45))
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C2" if "KPI Name" in cols else "A2"
    if len(df):
        ws.auto_filter.ref = ws.dimensions
    return ws


def build_workbook(masters, attr_diff, name_diff, long, out: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Ringkasan"
    ws.append(["NE", "IP", "Jumlah KPI di katalog IP", "Hanya di IP ini",
               "Beda atribut vs IP lain"])
    for c in ws[1]:
        c.fill, c.font = HDR_FILL, HDR_FONT
    r = 2
    for ne, m in masters.items():
        sheet = f"Master_{ne}"
        ips = [c[4:] for c in m.columns if c.startswith("Ada_")]
        n = len(m) + 1
        for ip in ips:
            col = get_column_letter(list(m.columns).index(f"Ada_{ip}") + 1)
            kcol = get_column_letter(list(m.columns).index("Ketersediaan") + 1)
            bcol = get_column_letter(list(m.columns).index("Beda_Atribut") + 1)
            ws.append([ne, ip,
                       f"=COUNTIF('{sheet}'!{col}2:{col}{n},\"Y\")",
                       f"=COUNTIF('{sheet}'!{kcol}2:{kcol}{n},\"Hanya {ip}\")",
                       f"=COUNTIFS('{sheet}'!{col}2:{col}{n},\"Y\",'{sheet}'!{bcol}2:{bcol}{n},\"?*\")"])
            r += 1
        ws.append([ne, "Semua IP",
                   f"=COUNTIF('{sheet}'!{kcol}2:{kcol}{n},\"Semua IP\")", "", ""])
        r += 1
    ws.append([])
    ws.append(["Catatan: kolom 'Hanya di IP ini' = counter yang tidak tersedia di server lain; "
               "report PRS yang memakai counter tersebut akan kosong bila dijalankan di IP lain."])
    ws.append(["Beda atribut = KPI ID sama, tetapi unit / Time Aggregation / Object Aggregation "
               "berbeda. Nilai hourly tetap sama; nilai daily/cluster bisa berbeda antar IP."])
    ws.append([f"Sumber: {', '.join(sorted(long['Source_File'].unique()))}"])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = BODY_FONT
    for i, w in enumerate([10, 12, 24, 18, 24], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for ne, m in masters.items():
        write_sheet(wb, f"Master_{ne}", m, {"KPI Name": 45, "Function Subset Name": 40},
                    warn_col="Beda_Atribut")
    if len(attr_diff):
        keep = [c for c in attr_diff.columns if not c.startswith("Ada_")
                and c not in ("Function Subset ID",)]
        write_sheet(wb, "Beda_Atribut", attr_diff[keep],
                    {"KPI Name": 42, "Function Subset Name": 36})
    write_sheet(wb, "Beda_Nama", name_diff if len(name_diff) else
                pd.DataFrame([{"NE": "-", "Jenis": "Tidak ada", "Kunci": "-",
                               "Detail": "Semua KPI ID konsisten nama antar IP"}]))
    wb.save(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", type=Path)
    ap.add_argument("--out-dir", type=Path, default=Path("."))
    a = ap.parse_args(argv)
    a.out_dir.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s",
                        datefmt="%H:%M:%S",
                        handlers=[logging.StreamHandler(sys.stdout),
                                  logging.FileHandler(a.out_dir / "prs_catalog.log",
                                                      encoding="utf-8")])
    try:
        long = pd.concat([read_catalog(p) for p in a.inputs], ignore_index=True)
    except ValueError as e:
        log.error("GAGAL: %s", e)
        return 1
    masters, attr_diff, name_diff = compare(long)
    long.to_csv(a.out_dir / "prs_catalog_master.csv", index=False)
    out = a.out_dir / "PRS_KPI_Catalog_Master.xlsx"
    build_workbook(masters, attr_diff, name_diff, long, out)
    log.info("Beda nama: %d | beda atribut: %d", len(name_diff), len(attr_diff))
    log.info("OUTPUT: %s", out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
