# [F1] dipindah dari ssh_app/ssh_profile.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
ssh_profile.py — ambil kerangka laporan SSH jadi berkas profil kecil
=====================================================================

Kenapa ada berkas ini: menunjuk laporan contoh setiap kali membuat draf itu
merepotkan. Laporan SSH berukuran ratusan MB — contoh yang dipakai di sini
122 MB — dan membukanya memakan waktu lama padahal yang diambil cuma 34 baris
nama KPI, ambang, dan level evaluasi.

Jadi kerangka itu diambil SEKALI, disimpan sebagai profil beberapa kilobyte,
lalu dipakai berulang. Laporan contoh hanya diperlukan lagi kalau formatnya
berubah — misalnya ada KPI baru atau ambangnya direvisi.

Profil juga membuat satu hal yang tadinya mustahil jadi mungkin: menyimpan
BEBERAPA profil untuk tipe proyek berbeda. Payload Grab tercatat berambang
>80% pada laporan HWI dan >70% pada EXP; dengan profil terpisah, perbedaan
itu tidak perlu diingat manual.

Pemakaian:
    python ssh_profile.py --contoh laporan_lama.xlsx --out profil_EXP.csv
    python ssh_profile.py --contoh laporan_hwi.xlsx --out profil_HWI.csv
    python ssh_profile.py --lihat profil_EXP.csv
"""

from __future__ import annotations

import argparse
import csv
from pathlib import Path

from openpyxl import load_workbook

HEADER_ROW = 3          # baris 3 di Excel: label kolom D-7 / D+7 / Result
FIRST_KPI_ROW = 4       # baris 4 ke bawah: kategori dan KPI
LAST_KPI_ROW = 60       # batas aman; baris kosong dihentikan sendiri

FIELDS = ["urutan", "jenis", "kpi", "level", "ambang", "kategori"]


def extract(path: Path, sheet: str = "4G KPI") -> tuple[list[dict], dict]:
    """
    Baca kerangka dari laporan. Baris kategori dikenali dari kolom level DAN
    ambang yang sama-sama kosong — bukan dari daftar nama yang dipatok, supaya
    kategori baru ikut terbaca tanpa mengubah kode.
    """
    book = load_workbook(path, read_only=True, data_only=True)
    if sheet not in book.sheetnames:
        book.close()
        raise SystemExit(f"Sheet '{sheet}' tidak ada. Yang tersedia: "
                         f"{book.sheetnames}")
    worksheet = book[sheet]
    rows = list(worksheet.iter_rows(min_row=1, max_row=LAST_KPI_ROW,
                                    max_col=20, values_only=True))
    book.close()

    labels = rows[HEADER_ROW - 1] if len(rows) >= HEADER_ROW else []
    layout = {
        "before": [str(v).strip() for v in labels[4:7] if v],
        "after": [str(v).strip() for v in labels[7:13] if v],
    }

    entries: list[dict] = []
    kategori = ""
    urutan = 0
    kosong_beruntun = 0
    for row in rows[FIRST_KPI_ROW - 1:]:
        name = str(row[1]).strip() if row[1] else ""
        if not name:
            kosong_beruntun += 1
            continue
        # Di bawah tabel KPI ada blok chart tertanam ("MAIN KPI - TREND",
        # "TRAFFIC 4G + 5G") yang bentuknya menyerupai baris kategori: nama
        # ada, level dan ambang kosong. Yang membedakannya adalah jeda baris
        # kosong sebelum blok itu — di dalam tabel, kategori selalu menempel
        # langsung pada baris KPI sebelumnya.
        if kosong_beruntun >= 2 and entries:
            break
        kosong_beruntun = 0
        level = str(row[2]).strip() if row[2] else ""
        ambang = row[3]
        if not level and (ambang is None or str(ambang).strip() == ""):
            kategori = name
            entries.append({"urutan": urutan, "jenis": "kategori", "kpi": name,
                            "level": "", "ambang": "", "kategori": ""})
            urutan += 1
            continue
        entries.append({
            "urutan": urutan, "jenis": "kpi", "kpi": name,
            "level": "Site" if level.lower().startswith("site") else "Sector",
            "ambang": "" if ambang is None else str(ambang).strip(),
            "kategori": kategori,
        })
        urutan += 1
    return entries, layout


def write_profile(entries: list[dict], layout: dict, out: Path) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("w", newline="", encoding="utf-8") as handle:
        handle.write(f"# profil laporan SSH — kolom Before: "
                     f"{' | '.join(layout['before'])}\n")
        handle.write(f"# kolom After: {' | '.join(layout['after'])}\n")
        handle.write("# Ambang boleh disunting di sini tanpa menyentuh kode. "
                     "Tambah baris kalau ada KPI baru.\n")
        writer = csv.DictWriter(handle, fieldnames=FIELDS)
        writer.writeheader()
        writer.writerows(entries)
    return out


def read_profile(path: Path) -> list[dict]:
    """Baca profil. Baris berawalan # diabaikan supaya catatan boleh ditulis."""
    lines = [line for line in path.read_text(encoding="utf-8-sig").splitlines()
             if not line.startswith("#")]
    return list(csv.DictReader(lines))


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Ambil kerangka laporan SSH jadi berkas profil")
    parser.add_argument("--contoh", help="laporan SSH lama (.xlsx)")
    parser.add_argument("--sheet", default="4G KPI")
    parser.add_argument("--out", default="profil_ssh_4g.csv")
    parser.add_argument("--lihat", help="tampilkan isi profil yang sudah ada")
    args = parser.parse_args()

    if args.lihat:
        entries = read_profile(Path(args.lihat))
        kpi = [e for e in entries if e["jenis"] == "kpi"]
        print(f"{len(kpi)} KPI dalam "
              f"{len([e for e in entries if e['jenis'] == 'kategori'])} kategori\n")
        print(f"{'KPI':44s} {'Level':8s} Ambang")
        for entry in entries:
            if entry["jenis"] == "kategori":
                print(f"\n[{entry['kpi']}]")
            else:
                print(f"  {entry['kpi'][:42]:44s} {entry['level']:8s} "
                      f"{entry['ambang']}")
        return

    if not args.contoh:
        parser.error("sebutkan --contoh atau --lihat")

    print(f"Membaca {Path(args.contoh).name} — laporan SSH biasanya besar, "
          f"jadi ini bisa memakan waktu…")
    entries, layout = extract(Path(args.contoh), args.sheet)
    path = write_profile(entries, layout, Path(args.out))

    kpi = [e for e in entries if e["jenis"] == "kpi"]
    kategori = [e for e in entries if e["jenis"] == "kategori"]
    tanpa_ambang = [e for e in kpi if not e["ambang"]]
    site_level = [e for e in kpi if e["level"] == "Site"]

    print(f"\nKPI            : {len(kpi)} dalam {len(kategori)} kategori")
    print(f"Level Site     : {len(site_level)}"
          + (f" ({', '.join(e['kpi'] for e in site_level)})" if site_level else ""))
    print(f"Tanpa ambang   : {len(tanpa_ambang)}")
    print(f"Kolom Before   : {len(layout['before'])} -> {layout['before']}")
    print(f"Kolom After    : {len(layout['after'])} -> {layout['after']}")
    if len(layout["before"]) != len(layout["after"]):
        print("  Before dan After beda jumlah kolom — laporan ini memecah "
              "sektor jadi beberapa beam.")
    print(f"\n-> {path}")
    print("Mulai sekarang tunjuk berkas ini, bukan laporan contohnya. "
          "Ambangnya boleh disunting langsung.")


if __name__ == "__main__":
    main()
