# [F1] dipindah dari cluster_siteref_toolkit/tools/reference_profiler.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
reference_profiler.py — profil isi folder reference/

Membaca seluruh isi folder reference dan melaporkan STRUKTURNYA: sheet apa
saja, kolom apa saja, berapa baris, contoh nilainya. Tidak pernah memuat file
besar sepenuhnya — semuanya disampel.

KENAPA INI DIBUAT
-----------------
Builder v11 mencari empat sumber (4G GCell, 2G GCell, EP JABO, Pairing JABO)
lewat pencocokan nama file. Kalau ada sumber yang ternyata berupa SHEET di
dalam workbook lain — bukan file tersendiri — pencocokan nama tidak akan
menemukannya, dan builder diam-diam bekerja tanpa sumber itu.

Profiler ini juga MEMBURU kolom yang sedang jadi pertanyaan terbuka:
pairing/keep-drop, Macro/Micro dan IBC (untuk miss-logic IBC vs Macro),
operator, cluster, dan tanggal MOCN. Hasilnya dikumpulkan di satu bagian
tersendiri supaya tidak tenggelam di antara ratusan kolom lain.

PEMAKAIAN
---------
    py reference_profiler.py reference/
    py reference_profiler.py reference/ --out-md profil.md --out-json profil.json
    py reference_profiler.py reference/ --rows 8        # contoh baris per tabel

DEPENDENSI
----------
    pandas, openpyxl                      wajib
    pyxlsb                                untuk .xlsb  ->  pip install pyxlsb
Kalau pyxlsb tidak ada, file .xlsb tetap didaftar tapi ditandai
'perlu pyxlsb' — tidak membuat skrip berhenti.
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

# Kolom yang sedang jadi pertanyaan terbuka. Dicari di SEMUA tabel yang
# terbaca, lalu dirangkum terpisah di akhir laporan.
HUNT = {
    "pairing":     (r"pair|keep.?drop|\bkeep\b|\bdrop\b",),
    # Versi pertama hanya mencari macro/micro/ibc dan MELEWATKAN kolom yang
    # sebenarnya memuat informasi itu: 'Site Type' di GCell 2G/4G. Pola ini
    # sekarang mencakup penamaan tidak langsung.
    "macro_ibc":   (r"macro|micro|\bibc\b|indoor|outdoor|site.?type|"
                    r"bts.?type|cell.?type|\bdas\b|\bpico\b|femto|"
                    r"repeater|kategori|category|tipe",),
    "operator":    (r"^operator$|operator",),
    "cluster":     (r"cluster",),
    "mocn":        (r"mocn",),
    "site_id":     (r"site.?id|tower.?id|new.?xl.?id",),
    "moentity":    (r"mo.?entity|cell.?name|gnodeb",),
}

BIG = 20 * 1024 * 1024          # di atas ini, penanganan ekstra hemat


# ---------------------------------------------------------------------------
# Pembantu
# ---------------------------------------------------------------------------

def human(n):
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:,.0f} {u}" if u == "B" else f"{n/1:.1f} {u}"
        n /= 1024
    return f"{n:.1f} GB"


def count_lines(path):
    """Hitung baris tanpa memuat file ke memori."""
    try:
        n = 0
        with open(path, "rb") as f:
            while True:
                b = f.read(1 << 20)
                if not b:
                    break
                n += b.count(b"\n")
        return n
    except Exception:
        return None


def sniff_sep(sample):
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except Exception:
        return ","


def col_samples(df, n=3):
    """Beberapa nilai contoh per kolom, dipendekkan."""
    out = {}
    for c in df.columns:
        vals = [str(v) for v in df[c].dropna().unique()[:n]]
        out[str(c)] = [v[:40] for v in vals]
    return out


# ---------------------------------------------------------------------------
# Pembaca per tipe
# ---------------------------------------------------------------------------

def profile_csv(path, nrows):
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        head = f.read(64 * 1024)
    sep = sniff_sep(head[:8192])
    enc = "utf-8"
    try:
        df = pd.read_csv(path, nrows=nrows, sep=sep, encoding=enc,
                         on_bad_lines="skip", low_memory=False)
    except UnicodeDecodeError:
        enc = "latin-1"
        df = pd.read_csv(path, nrows=nrows, sep=sep, encoding=enc,
                         on_bad_lines="skip", low_memory=False)
    lines = count_lines(path)
    return [{
        "table": path.name,
        "rows": (lines - 1) if lines else None,
        "cols": len(df.columns),
        "columns": [str(c) for c in df.columns],
        "samples": col_samples(df),
        "note": f"sep={sep!r} enc={enc}",
    }]


def profile_xlsx(path, nrows):
    """Semua sheet. openpyxl read_only supaya file besar tidak menghabiskan RAM."""
    import openpyxl
    tables = []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            rows = ws.iter_rows(values_only=True)
            # Header tidak selalu di baris 1 — ambil baris pertama yang punya
            # >=3 sel terisi dan mayoritas berupa teks.
            header, skipped = None, 0
            for r in rows:
                filled = [c for c in r if c is not None and str(c).strip()]
                # Baris spanduk (mis. sel gabungan berisi 'Rinjani' berulang)
                # lolos uji lama dan salah dikira header. Header sejati punya
                # nilai yang beragam.
                is_banner = len(filled) >= 3 and len({str(c).strip() for c in filled}) <= 2
                if (len(filled) >= 3 and not is_banner
                        and sum(isinstance(c, str) for c in filled) >= len(filled) * 0.6):
                    header = [str(c).strip() if c is not None else "" for c in r]
                    break
                skipped += 1
                if skipped > 30:
                    break
            sample = []
            if header:
                for i, r in enumerate(rows):
                    if i >= nrows:
                        break
                    sample.append(r)
            tables.append({
                "table": name,
                "rows": ws.max_row,
                "cols": len(header) if header else (ws.max_column or 0),
                "columns": [c for c in (header or []) if c],
                "samples": ({h: [str(s[j])[:40] for s in sample[:3]
                                 if j < len(s) and s[j] is not None]
                             for j, h in enumerate(header) if h}
                            if header else {}),
                "note": f"header dilewati {skipped} baris" if skipped else "",
            })
    finally:
        wb.close()
    return tables


def profile_xlsb(path, nrows):
    try:
        import pyxlsb  # noqa: F401
    except ImportError:
        return [{"table": "(semua sheet)", "rows": None, "cols": None,
                 "columns": [], "samples": {},
                 "note": "perlu pyxlsb — jalankan: pip install pyxlsb"}]
    tables = []
    xl = pd.ExcelFile(path, engine="pyxlsb")
    for name in xl.sheet_names:
        try:
            df = pd.read_excel(xl, sheet_name=name, nrows=nrows)
        except Exception as e:
            tables.append({"table": name, "rows": None, "cols": None,
                           "columns": [], "samples": {}, "note": f"gagal: {e}"})
            continue
        tables.append({
            "table": name, "rows": None, "cols": len(df.columns),
            "columns": [str(c) for c in df.columns],
            "samples": col_samples(df),
            "note": "jumlah baris tidak dihitung (xlsb)",
        })
    return tables


def profile_xml(path, nrows):
    """Struktur, bukan isi: tag akar, tag anak, jumlah per tag."""
    import xml.etree.ElementTree as ET
    from collections import Counter
    try:
        tree = ET.parse(path)
    except Exception as e:
        return [{"table": "(xml)", "rows": None, "cols": None, "columns": [],
                 "samples": {}, "note": f"gagal parse: {e}"}]
    root = tree.getroot()
    tags = Counter(el.tag for el in root.iter())
    attrs = sorted({a for el in root.iter() for a in el.attrib})
    return [{
        "table": f"<{root.tag}>",
        "rows": sum(tags.values()),
        "cols": len(attrs),
        "columns": attrs[:60],
        "samples": {t: [str(n)] for t, n in tags.most_common(12)},
        "note": "isi XML: nama tag -> jumlah kemunculan",
    }]


def profile_zip(path, nrows):
    tables = []
    try:
        with zipfile.ZipFile(path) as z:
            for info in z.infolist()[:40]:
                if info.is_dir():
                    continue
                entry = {"table": info.filename, "rows": None,
                         "cols": None, "columns": [], "samples": {},
                         "note": f"{human(info.file_size)} di dalam zip"}
                if info.filename.lower().endswith(".csv") and info.file_size < BIG:
                    try:
                        raw = z.read(info.filename)
                        df = pd.read_csv(io.BytesIO(raw), nrows=nrows,
                                         on_bad_lines="skip", low_memory=False)
                        entry.update(cols=len(df.columns),
                                     columns=[str(c) for c in df.columns],
                                     samples=col_samples(df),
                                     rows=raw.count(b"\n") - 1)
                    except Exception as e:
                        entry["note"] += f" | gagal baca: {e}"
                tables.append(entry)
    except Exception as e:
        tables.append({"table": "(zip)", "rows": None, "cols": None,
                       "columns": [], "samples": {}, "note": f"gagal: {e}"})
    return tables


DISPATCH = {".csv": profile_csv, ".tsv": profile_csv, ".txt": None,
            ".xlsx": profile_xlsx, ".xlsm": profile_xlsx,
            ".xlsb": profile_xlsb, ".xml": profile_xml, ".zip": profile_zip}


# ---------------------------------------------------------------------------

def profile_file(path: Path, nrows):
    ext = path.suffix.lower()
    rec = {"path": str(path), "name": path.name, "ext": ext,
           "size": path.stat().st_size, "tables": [], "error": None}
    fn = DISPATCH.get(ext)
    if fn is None:
        rec["tables"] = [{"table": "-", "rows": None, "cols": None,
                          "columns": [], "samples": {},
                          "note": "tidak diprofilkan (bukan tabel)"}]
        return rec
    try:
        rec["tables"] = fn(path, nrows)
    except Exception as e:
        rec["error"] = str(e)
    return rec


def hunt(records):
    """Kumpulkan kolom yang cocok dengan pola pertanyaan terbuka."""
    found = {k: [] for k in HUNT}
    for rec in records:
        for t in rec["tables"]:
            for c in t.get("columns", []):
                for key, pats in HUNT.items():
                    if any(re.search(p, str(c), re.I) for p in pats):
                        found[key].append((rec["name"], t["table"], c))
    return found


def write_md(records, found, out):
    L = []
    A = L.append
    A("# Profil folder reference\n")
    A(f"{len(records)} file diperiksa.\n")

    A("\n## Ringkas\n")
    A("| File | Tipe | Ukuran | Tabel/Sheet |")
    A("| --- | --- | ---: | --- |")
    for r in sorted(records, key=lambda x: x["name"].lower()):
        names = ", ".join(t["table"] for t in r["tables"][:4])
        if len(r["tables"]) > 4:
            names += f" … (+{len(r['tables'])-4})"
        A(f"| {r['name']} | {r['ext'] or '-'} | {human(r['size'])} | "
          f"{names or '-'} |")

    A("\n## Kolom yang sedang dicari\n")
    A("Dikumpulkan terpisah karena berkaitan dengan pertanyaan yang belum "
      "terjawab: miss-logic IBC vs Macro, pemisahan operator XL/SF, dan "
      "rekonsiliasi cluster ke tracker.\n")
    for key, hits in found.items():
        A(f"\n**{key}** — {len(hits)} kolom")
        if not hits:
            A("\n> tidak ditemukan di file mana pun\n")
            continue
        A("")
        A("| File | Sheet/Tabel | Kolom |")
        A("| --- | --- | --- |")
        for f, t, c in hits[:40]:
            A(f"| {f} | {t} | `{c}` |")
        if len(hits) > 40:
            A(f"\n… dan {len(hits)-40} lagi")

    A("\n## Rincian per file\n")
    for r in sorted(records, key=lambda x: x["name"].lower()):
        A(f"\n### {r['name']}")
        A(f"\n`{r['path']}` · {human(r['size'])}")
        if r["error"]:
            A(f"\n> GAGAL: {r['error']}\n")
            continue
        for t in r["tables"]:
            head = f"\n**{t['table']}**"
            bits = []
            if t.get("rows") is not None:
                bits.append(f"{t['rows']:,} baris")
            if t.get("cols"):
                bits.append(f"{t['cols']} kolom")
            if t.get("note"):
                bits.append(t["note"])
            if bits:
                head += " — " + " · ".join(bits)
            A(head)
            cols = t.get("columns") or []
            if cols:
                A("")
                A("| # | Kolom | Contoh |")
                A("| ---: | --- | --- |")
                for i, c in enumerate(cols, 1):
                    ex = ", ".join(t.get("samples", {}).get(c, [])[:2])
                    A(f"| {i} | `{c}` | {ex} |")
    Path(out).write_text("\n".join(L), encoding="utf-8")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("folder")
    ap.add_argument("--rows", type=int, default=5,
                    help="baris contoh yang dibaca per tabel (default 5)")
    ap.add_argument("--out-md", default="profil_reference.md")
    ap.add_argument("--out-json", default="profil_reference.json")
    a = ap.parse_args(argv)

    root = Path(a.folder)
    if not root.is_dir():
        raise SystemExit(f"Bukan folder: {root}")

    files = [p for p in sorted(root.rglob("*")) if p.is_file()]
    print(f"{len(files)} file ditemukan di {root}\n")

    records = []
    for p in files:
        rel = p.relative_to(root)
        print(f"  {str(rel)[:60]:<62}", end="", flush=True)
        rec = profile_file(p, a.rows)
        rec["path"] = str(rel)
        records.append(rec)
        if rec["error"]:
            print("GAGAL")
        else:
            n = len(rec["tables"])
            print(f"{n} tabel" if n != 1 else "ok")

    found = hunt(records)
    write_md(records, found, a.out_md)
    Path(a.out_json).write_text(
        json.dumps({"records": records,
                    "hunt": {k: [list(x) for x in v] for k, v in found.items()}},
                   indent=2, ensure_ascii=False), encoding="utf-8")

    print("\nKolom kunci yang ditemukan:")
    for k, v in found.items():
        print(f"  {k:<12} {len(v)}")
    print(f"\nDitulis: {a.out_md}, {a.out_json}")


if __name__ == "__main__":
    main()
