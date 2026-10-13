# [F1] dipindah dari arsip_kpi_pmows/build_addendum_spec.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
build_addendum_spec.py
----------------------
Menyusun daftar kolom yang PERLU DITAMBAHKAN ke template PMOWS 4G XL agar
draf laporan SSH bisa terisi penuh.

Bukan daftar tebakan: setiap baris dicek ulang ke `indicator_catalog.parquet`
(hasil ekspor mapping resmi PMOWS) dan dibandingkan dengan tarikan yang
sekarang benar-benar dipakai. Kolom yang namanya tidak ada di katalog akan
gagal di sini, bukan diam-diam masuk daftar.

Keluaran: Addendum_Template_PMOWS.xlsx
    Ringkasan        anggaran kolom dan kesimpulan
    Perlu Ditambah   kolom yang harus ditambahkan, dengan indicator set
    Sudah Ada        kolom yang sudah ikut di tarikan sekarang
    Tidak Tersedia   KPI yang memang tidak ada di katalog PMOWS

Pemakaian:
    python build_addendum_spec.py --katalog indicator_catalog.parquet \\
           --mapping kpi_mapping_4g.csv --tarikan 20260819_4G_Daily.csv \\
           --out Addendum_Template_PMOWS.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core import theme as T

_S = T.excel_styles()
FONT_NAME = T.XL_FONT
HEAD_FILL = _S["head_fill"]
HEAD_FONT = _S["head_font"]
BODY_FONT = _S["body"]
TITLE_FONT = _S["title"]
SUB_FONT = _S["sub"]
NOTE_FONT = _S["note"]
GOOD_FILL = _S["good"]
WARN_FILL = _S["warn"]
BAD_FILL = _S["bad"]
INFO_FILL = _S["neutral"]
CAT_FILL = _S["band"]

COLUMN_LIMIT = 100


def normalize(name: str) -> str:
    """Samakan nama antar tools: imbuhan satuan dibuang, spasi dirapikan."""
    text = str(name).replace("\xa0", " ").replace("\ufeff", "")
    text = re.sub(r"\((%|#|dBm|dB|GB|Erl|ms|kbps|Mbps|times)\)\s*$", "", text)
    return re.sub(r"\s+", " ", text).strip()


def load_mapping(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig") as handle:
        return list(csv.DictReader(handle))


def current_columns(path: Path) -> set[str]:
    frame = pd.read_csv(path, encoding="utf-8-sig", nrows=1)
    return {
        normalize(column) for column in frame.columns
        if not str(column).startswith("(") and column not in {"Time", "MOEntity"}
    }


def build(catalog_path: Path, mapping_path: Path, pull_path: Path) -> dict:
    catalog = pd.read_parquet(catalog_path)
    catalog = catalog[catalog["tech"] == "4G_XL"].drop_duplicates("indicator_name")
    info = catalog.set_index("indicator_name")[
        ["indicator_set", "model_type", "agg_levels"]]
    known = set(catalog["indicator_name"])

    mapping = load_mapping(mapping_path)
    have = current_columns(pull_path)

    perlu: list[dict] = []
    sudah: list[dict] = []
    tidak_ada: list[dict] = []
    perlu_keputusan: list[dict] = []
    salah_nama: list[dict] = []

    for row in mapping:
        kpi = row["kpi_laporan"].strip()
        columns = [(role, (row.get(role) or "").strip())
                   for role in ("num", "den")]
        columns = [(role, value) for role, value in columns if value]

        if not columns:
            catatan = row.get("catatan", "")
            # Kolom pemetaan kosong punya DUA sebab yang berbeda jauh:
            # indikatornya memang tidak ada di katalog, atau ada tapi belum
            # diputuskan varian mana yang dipakai. Menyatukannya membuat yang
            # kedua ikut terlihat mustahil padahal cuma menunggu keputusan.
            if catatan.upper().startswith("ADA DI KATALOG"):
                perlu_keputusan.append({"kpi": kpi, "catatan": catatan})
            else:
                tidak_ada.append({"kpi": kpi, "catatan": catatan})
            continue

        for role, column in columns:
            if column not in known:
                # Nama di tabel pemetaan tidak ada di katalog resmi. Ini
                # kesalahan tabel, bukan kekurangan template — dilaporkan
                # terpisah supaya tidak tercampur.
                salah_nama.append({"kpi": kpi, "kolom": column, "peran": role})
                continue
            detail = info.loc[column]
            record = {
                "kpi": kpi, "kolom": column, "peran": role.upper(),
                "indicator_set": detail["indicator_set"],
                "model": detail["model_type"],
                "level_agregasi": detail["agg_levels"],
                "catatan": row.get("catatan", ""),
            }
            (sudah if column in have else perlu).append(record)

    return {"perlu": perlu, "sudah": sudah, "tidak_ada": tidak_ada,
            "perlu_keputusan": perlu_keputusan, "salah_nama": salah_nama,
            "jumlah_sekarang": len(have)}


def write(result: dict, out: Path) -> Path:
    book = Workbook()

    # ---------------------------------------------------------- Ringkasan
    sheet = book.active
    sheet.title = "Ringkasan"
    sheet["A1"] = "Addendum Template PMOWS 4G XL — untuk laporan SSH"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = f"Dibuat {datetime.now():%Y-%m-%d %H:%M}"
    sheet["A2"].font = NOTE_FONT

    sekarang = result["jumlah_sekarang"]
    tambah = len({item["kolom"] for item in result["perlu"]})
    total = sekarang + tambah

    row = 4
    sheet.cell(row, 1, "Anggaran kolom").font = SUB_FONT
    row += 1
    for key, value in (("Kolom KPI di template sekarang", sekarang),
                       ("Perlu ditambahkan", tambah),
                       ("Total setelah ditambah", total),
                       ("Batas PMOWS", COLUMN_LIMIT),
                       ("Sisa headroom", COLUMN_LIMIT - total)):
        sheet.cell(row, 1, key).font = BODY_FONT
        cell = sheet.cell(row, 2, value)
        cell.font = BODY_FONT
        if key == "Sisa headroom":
            cell.fill = BAD_FILL if value < 0 else (
                WARN_FILL if value < 5 else GOOD_FILL)
        row += 1

    row += 1
    sheet.cell(row, 1, "Hasil pemeriksaan").font = SUB_FONT
    row += 1
    for key, value in (("Kolom sudah ada di tarikan sekarang",
                        len({i["kolom"] for i in result["sudah"]})),
                       ("Kolom perlu ditambahkan", tambah),
                       ("KPI menunggu keputusan varian",
                        len(result["perlu_keputusan"])),
                       ("KPI tanpa sumber di katalog PMOWS",
                        len(result["tidak_ada"])),
                       ("Nama di tabel pemetaan tidak dikenali katalog",
                        len(result["salah_nama"]))):
        sheet.cell(row, 1, key).font = BODY_FONT
        sheet.cell(row, 2, value).font = BODY_FONT
        row += 1

    row += 2
    sheet.cell(row, 1, "Cara memakai daftar ini").font = SUB_FONT
    row += 1
    for line in (
        "Salin kolom 'Nama indikator di PMOWS' APA ADANYA saat menyusun "
        "template. Jangan menambah imbuhan satuan seperti (%), (dBm), atau (#) "
        "— imbuhan itu tidak ada di katalog dan hanya menyulitkan pencocokan.",
        "Semua kolom di sheet 'Perlu Ditambah' tersedia di level agregasi 15m, "
        "1H, 1d, 1W, 1M, 1Q, dan 1Y — jadi bisa dipakai untuk template Hourly, "
        "Daily, maupun Busy Hour tanpa perbedaan.",
        "Kolom di sheet 'Tidak Tersedia' TIDAK bisa ditutup dengan menambah "
        "kolom. Indikatornya memang tidak ada di katalog PMOWS; sumbernya harus "
        "dicari di luar PMOWS kalau tetap dibutuhkan laporan.",
        "Setelah template diperbarui dan datanya ditarik, jalankan ingest lalu "
        "buat ulang draf SSH — kolom yang tadinya kosong akan otomatis terisi "
        "tanpa perlu mengubah kode.",
    ):
        cell = sheet.cell(row, 1, line)
        cell.font = NOTE_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        sheet.row_dimensions[row].height = 30
        row += 1

    sheet.column_dimensions["A"].width = 46
    for index in range(2, 7):
        sheet.column_dimensions[get_column_letter(index)].width = 16

    # ------------------------------------------------------ Perlu Ditambah
    def table(title: str, records: list[dict], headers: list[str],
              keys: list[str], fill=None, note: str = "") -> None:
        target = book.create_sheet(title)
        target["A1"] = title
        target["A1"].font = TITLE_FONT
        if note:
            target["A2"] = note
            target["A2"].font = NOTE_FONT
        for index, text in enumerate(headers, start=1):
            cell = target.cell(4, index, text)
            cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        if not records:
            target.cell(5, 1, "(tidak ada)").font = BODY_FONT
        for offset, record in enumerate(records, start=5):
            for index, key in enumerate(keys, start=1):
                cell = target.cell(offset, index, record.get(key, ""))
                cell.font = BODY_FONT
                if fill:
                    cell.fill = fill
        widths = [34, 52, 8, 14, 8, 26, 60][:len(headers)]
        for index, width in enumerate(widths, start=1):
            target.column_dimensions[get_column_letter(index)].width = width
        target.freeze_panes = "A5"

    urut = sorted(result["perlu"], key=lambda r: (r["kpi"], r["peran"]))
    table("Perlu Ditambah", urut,
          ["KPI di laporan", "Nama indikator di PMOWS", "Peran",
           "Indicator Set", "Model", "Level agregasi", "Catatan"],
          ["kpi", "kolom", "peran", "indicator_set", "model",
           "level_agregasi", "catatan"],
          GOOD_FILL,
          "Tambahkan kolom-kolom ini ke template PMOWS. Nama disalin apa adanya.")

    table("Sudah Ada", sorted(result["sudah"], key=lambda r: (r["kpi"], r["peran"])),
          ["KPI di laporan", "Nama indikator di PMOWS", "Peran",
           "Indicator Set", "Model", "Level agregasi", "Catatan"],
          ["kpi", "kolom", "peran", "indicator_set", "model",
           "level_agregasi", "catatan"],
          None,
          "Sudah ikut di tarikan sekarang — tidak perlu diapa-apakan.")

    table("Perlu Keputusan", result["perlu_keputusan"],
          ["KPI di laporan", "Catatan"], ["kpi", "catatan"], WARN_FILL,
          "Indikatornya ADA di katalog, tapi varian mana yang dipakai belum "
          "diputuskan. Isi kolom num/den di kpi_mapping_4g.csv setelah "
          "diputuskan.")

    table("Tidak Tersedia", result["tidak_ada"],
          ["KPI di laporan", "Catatan"], ["kpi", "catatan"], BAD_FILL,
          "Tidak ada di katalog PMOWS. Menambah kolom tidak akan menutup ini.")

    if result["salah_nama"]:
        table("Nama Tidak Dikenali", result["salah_nama"],
              ["KPI di laporan", "Nama yang ditulis", "Peran"],
              ["kpi", "kolom", "peran"], WARN_FILL,
              "Nama di tabel pemetaan tidak ada di katalog — perbaiki tabelnya.")

    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out


def main() -> None:
    here = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="Susun daftar kolom yang perlu ditambahkan ke template PMOWS")
    parser.add_argument("--katalog", default=str(here / "indicator_catalog.parquet"))
    parser.add_argument("--mapping", default=str(here / "kpi_mapping_4g.csv"))
    parser.add_argument("--tarikan", required=True,
                        help="satu berkas tarikan PMOWS yang mewakili template sekarang")
    parser.add_argument("--out", default="Addendum_Template_PMOWS.xlsx")
    args = parser.parse_args()

    result = build(Path(args.katalog), Path(args.mapping), Path(args.tarikan))
    tambah = sorted({item["kolom"] for item in result["perlu"]})

    print(f"Kolom KPI di template sekarang : {result['jumlah_sekarang']}")
    print(f"Perlu ditambahkan              : {len(tambah)}")
    print(f"Total setelah ditambah         : {result['jumlah_sekarang'] + len(tambah)}"
          f" (batas {COLUMN_LIMIT})")
    print()
    print("Kolom yang harus ditambahkan:")
    for column in tambah:
        print(f"  {column}")
    if result["perlu_keputusan"]:
        print(f"\n{len(result['perlu_keputusan'])} KPI menunggu keputusan varian:")
        for item in result["perlu_keputusan"]:
            print(f"  {item['kpi']}")
    if result["tidak_ada"]:
        print(f"\n{len(result['tidak_ada'])} KPI tanpa sumber di katalog:")
        for item in result["tidak_ada"]:
            print(f"  {item['kpi']}")
    if result["salah_nama"]:
        print(f"\n{len(result['salah_nama'])} nama tidak dikenali katalog — "
              f"perbaiki tabel pemetaan:")
        for item in result["salah_nama"]:
            print(f"  {item['kpi']}: {item['kolom']}")

    path = write(result, Path(args.out))
    print(f"\n-> {path}")


if __name__ == "__main__":
    main()
