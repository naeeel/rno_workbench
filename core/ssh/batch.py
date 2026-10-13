# [F1] dipindah dari ssh_app/ssh_batch.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
ssh_batch.py — draf SSH untuk semua site ZMG sekaligus, window otomatis
========================================================================

Menjawab kebutuhan: window Before/After tidak lagi diketik manual per site
lewat ssh_draft.py --before/--after. Sumbernya SSH Task Plan (kolom
`Partner` dan `MOCN Date`), dan aturan window disepakati bersama pengguna
(2026-09-16):

    After  = MOCN Date .. --sampai (default hari ini)
    Before = sepanjang After, berakhir persis di hari sebelum MOCN Date,
             MENTOK maksimum 30 hari (H-30 dari MOCN Date)

Site yang dipakai: hanya Partner == "ZMG", dan hanya yang punya MOCN Date
terisi (site yang belum dijadwalkan MOCN dilewati, dicatat di sheet
"Dilewati").

Semua site digabung ke SATU file Excel: satu sheet "4G KPI" per site (lihat
ssh_draft.write_site_sheet), plus sheet "Ringkasan" (daftar site, window,
jumlah PASS/NOT PASS) dan "Dilewati" (site ZMG tanpa MOCN Date atau tanpa
data arsip).

Pemakaian:
    python ssh_batch.py --archive ./archive --contoh profil_ssh_4g_EXP.csv \\
           --plan "SSH_TASK_Plan.xlsx" --tech 4G_XL --grain 1d \\
           --out Draf_SSH_ZMG.xlsx
"""

from __future__ import annotations

import argparse
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from core.ssh import draft as ssh_draft
from core import theme as T

_S = T.excel_styles()
HEAD_FILL, HEAD_FONT = _S["head_fill"], _S["head_font"]
BODY_FONT, TITLE_FONT = _S["body"], _S["title"]
NOTE_FONT = _S["note"]
WARN_FILL = _S["warn"]

MAKS_BEFORE_HARI = 30
#: PMOWS realistis hanya bisa ditarik sekitar 3 bulan ke belakang dari hari
#: ini — bukan sejauh MOCN Date site yang MOCN-nya sudah lama. Site dengan
#: window Before yang jatuh sebelum batas ini akan dipangkas (bukan
#: dilewati seluruhnya), dan dicatat mana yang terpangkas.
RETENSI_HARI_DEFAULT = 90
PARTNER_DIPAKAI = "ZMG"

#: Nama kolom yang dicari di sheet SSH Task Plan. Beberapa sheet di file itu
#: memakai "Site ID" sebagai identitas site, sebagian "New XL ID" — dua-duanya
#: sama untuk site XL biasa, jadi dipakai salah satu yang tersedia.
KOLOM_SITE = ("New XL ID", "Site ID")
KOLOM_MOCN = "MOCN Date"
KOLOM_PARTNER = "Partner"


def load_zmg_plan(path: Path, sheet: str = "SSH Sitelist") -> tuple[list[dict], list[dict]]:
    """
    Baca SSH Task Plan, ambil site Partner == ZMG.

    Mengembalikan (site_list, dilewati):
        site_list = [{"site_id": str, "mocn_date": date}, ...] — punya MOCN Date
        dilewati  = [{"site_id": str, "alasan": str}, ...] — ZMG tapi MOCN Date kosong
    """
    book = load_workbook(path, read_only=True, data_only=True)
    if sheet not in book.sheetnames:
        book.close()
        raise SystemExit(f"Sheet '{sheet}' tidak ada. Yang tersedia: {book.sheetnames}")
    ws = book[sheet]
    rows = list(ws.iter_rows(values_only=True))
    book.close()
    if not rows:
        return [], []

    header = [str(h).strip() if h else "" for h in rows[0]]
    site_col = next((header.index(k) for k in KOLOM_SITE if k in header), None)
    mocn_col = header.index(KOLOM_MOCN) if KOLOM_MOCN in header else None
    partner_col = header.index(KOLOM_PARTNER) if KOLOM_PARTNER in header else None
    if site_col is None or mocn_col is None or partner_col is None:
        book.close()
        raise SystemExit(
            "Kolom yang dibutuhkan tidak lengkap di sheet ini. Dicari: "
            f"salah satu dari {KOLOM_SITE}, '{KOLOM_MOCN}', '{KOLOM_PARTNER}'. "
            f"Yang ada: {header}")

    site_list, dilewati = [], []
    seen = set()
    for row in rows[1:]:
        if not row or not row[site_col]:
            continue
        site_id = str(row[site_col]).strip()
        partner = str(row[partner_col]).strip() if row[partner_col] else ""
        if partner != PARTNER_DIPAKAI:
            continue
        if site_id in seen:
            continue
        seen.add(site_id)
        mocn_raw = row[mocn_col]
        mocn_date = mocn_raw.date() if isinstance(mocn_raw, datetime) else (
            mocn_raw if isinstance(mocn_raw, date) else None)
        if mocn_date is None:
            dilewati.append({"site_id": site_id, "alasan": "MOCN Date kosong/belum terjadwal"})
            continue
        site_list.append({"site_id": site_id, "mocn_date": mocn_date})
    return site_list, dilewati


def compute_windows(mocn_date: date, sampai: date,
                    retensi_hari: int = RETENSI_HARI_DEFAULT
                    ) -> dict | None:
    """
    Hitung window (before, after) otomatis dari MOCN Date, mengikuti aturan:
    After = MOCN Date..sampai; Before = sepanjang After, mentok
    MAKS_BEFORE_HARI, berakhir H-1 dari MOCN Date — dipangkas supaya tidak
    minta tanggal yang lebih tua dari `retensi_hari` hari ke belakang dari
    `sampai` (data setua itu realistis sudah tidak bisa ditarik dari PMOWS).

    None kalau `sampai` belum melewati MOCN Date (site belum punya data After).

    Mengembalikan dict {"before", "after", "before_terpangkas"}:
    - "before"/"after": (awal, akhir) ISO-date
    - "before_terpangkas": True kalau Before jadi lebih pendek dari yang
      seharusnya (sepanjang After) karena kena batas retensi, sehingga
      jumlah hari Before != jumlah hari After — dipakai untuk peringatan,
      bukan untuk menggagalkan site itu.
    """
    after_start = mocn_date
    after_end = sampai
    if after_end < after_start:
        return None
    after_len = (after_end - after_start).days + 1
    before_len = min(after_len, MAKS_BEFORE_HARI)
    before_end = mocn_date - timedelta(days=1)
    before_start = before_end - timedelta(days=before_len - 1)

    retensi_floor = sampai - timedelta(days=retensi_hari)
    terpangkas = False
    if before_end < retensi_floor:
        # Seluruh window Before di luar jangkauan realistis PMOWS.
        return {"before": None, "after": (after_start.isoformat(), after_end.isoformat()),
               "before_terpangkas": True}
    if before_start < retensi_floor:
        before_start = retensi_floor
        terpangkas = True

    return {"before": (before_start.isoformat(), before_end.isoformat()),
           "after": (after_start.isoformat(), after_end.isoformat()),
           "before_terpangkas": terpangkas}


def site_ids_terpakai(site_list: list[dict], sampai: date,
                      retensi_hari: int = RETENSI_HARI_DEFAULT) -> list[str]:
    """
    Site ID yang benar-benar akan diproses run() — sudah disaring lewat
    compute_windows (MOCN Date sudah lewat `sampai`, dan Before-nya tidak
    seluruhnya di luar jangkauan retensi). Ini daftar yang dipakai
    membangkitkan TQL, bukan seluruh site di plan mentah.
    """
    hasil = []
    for entry in site_list:
        windows = compute_windows(entry["mocn_date"], sampai, retensi_hari)
        if windows is not None and windows["before"] is not None:
            hasil.append(entry["site_id"])
    return hasil


def export_site_list(site_list: list[dict], out: Path) -> Path:
    """
    Tulis daftar Site ID yang akan diquery ke PMOWS.

    Ini langkah SEBELUM app bisa berbuat apa-apa: PMOWS ditarik manual per
    daftar site, dan hasil tarikannya baru dimasukkan ke app. Daftar ini
    yang dipakai sebagai filter di PMOWS.

    .txt = satu Site ID per baris, siap ditempel ke kotak filter PMOWS.
    .xlsx = daftar plus MOCN Date dan rentang yang akan dipakai, supaya
            terlihat tanggal berapa saja yang datanya harus ada.
    """
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.suffix.lower() == ".txt":
        out.write_text("\n".join(e["site_id"] for e in site_list),
                       encoding="utf-8")
        return out

    book = Workbook()
    sheet = book.active
    sheet.title = "Site untuk PMOWS"
    sheet["A1"] = f"Site {PARTNER_DIPAKAI} yang akan diquery ke PMOWS"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = (f"{len(site_list)} site · dibuat {datetime.now():%Y-%m-%d %H:%M}")
    sheet["A2"].font = NOTE_FONT
    for index, text in enumerate(["Site ID", "MOCN Date"], start=1):
        cell = sheet.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for offset, item in enumerate(site_list, start=5):
        sheet.cell(offset, 1, item["site_id"]).font = BODY_FONT
        sheet.cell(offset, 2, item["mocn_date"].isoformat()).font = BODY_FONT
    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["B"].width = 14
    book.save(out)
    return out


def tanggal_diperlukan(site_list: list[dict], sampai: date,
                       retensi_hari: int = RETENSI_HARI_DEFAULT) -> tuple[str, str] | None:
    """
    Rentang tanggal menyeluruh yang harus ada di tarikan PMOWS supaya semua
    site di daftar bisa dihitung: dari Before paling awal sampai After
    paling akhir. Site yang Before-nya seluruhnya di luar jangkauan retensi
    (lihat compute_windows) tidak disertakan, karena site itu akan
    dilewati di run() juga — jadi angka di sini mencerminkan apa yang
    benar-benar akan dipakai, bukan MOCN Date paling tua di plan.
    """
    awal, akhir = None, None
    for entry in site_list:
        windows = compute_windows(entry["mocn_date"], sampai, retensi_hari)
        if windows is None or windows["before"] is None:
            continue
        before, after = windows["before"], windows["after"]
        awal = before[0] if awal is None else min(awal, before[0])
        akhir = after[1] if akhir is None else max(akhir, after[1])
    return (awal, akhir) if awal else None


def run(archive: Path, sample: Path, mapping: Path, site_list: list[dict],
        dilewati: list[dict], sampai: date, tech: str, grain: str, out: Path,
        should_cancel=None, report=print, band_lookup: dict | None = None,
        retensi_hari: int = RETENSI_HARI_DEFAULT):
    """
    Bangun draf gabungan untuk semua site di `site_list` ke satu workbook.

    Dipisah dari main() supaya GUI (app_ssh.py) dan CLI memakai jalur yang
    sama persis.

    `band_lookup` (Cellname -> band dari siteref) diteruskan ke ssh_draft
    untuk memisahkan KPI per band. `retensi_hari` membatasi seberapa jauh
    Before boleh mundur — lihat compute_windows.

    `dilewati` dipakai sebagai daftar awal dan ditambahi di sini untuk site
    yang gagal diproses. Mengembalikan (path, ringkasan, dilewati) atau None
    kalau dibatalkan.
    """
    dilewati = list(dilewati)
    book = Workbook()
    book.remove(book.active)
    ringkasan_rows = []

    for nomor, entry in enumerate(site_list, start=1):
        if should_cancel is not None and should_cancel():
            return None
        site_id, mocn_date = entry["site_id"], entry["mocn_date"]
        windows = compute_windows(mocn_date, sampai, retensi_hari)
        if windows is None:
            dilewati.append({"site_id": site_id,
                             "alasan": f"MOCN Date ({mocn_date}) belum lewat dari {sampai}"})
            continue
        if windows["before"] is None:
            dilewati.append({
                "site_id": site_id,
                "alasan": (f"Before seluruhnya di luar jangkauan retensi PMOWS "
                          f"(~{retensi_hari} hari ke belakang dari {sampai}) — "
                          f"MOCN Date-nya {mocn_date}")})
            continue
        before, after = windows["before"], windows["after"]

        catatan_pangkas = " [Before dipangkas kena retensi]" if windows["before_terpangkas"] else ""
        report(f"[{nomor}/{len(site_list)}] {site_id} "
               f"Before {before[0]}..{before[1]} · After {after[0]}..{after[1]}"
               f"{catatan_pangkas}")

        baris, sectors, belum = ssh_draft.build(
            archive, sample, mapping, before, after, site_id, tech, grain,
            should_cancel=should_cancel, band_lookup=band_lookup)

        if not sectors:
            dilewati.append({"site_id": site_id,
                             "alasan": "tidak ada data arsip untuk site/window ini"})
            continue

        counts = ssh_draft.write_site_sheet(
            book, site_id, baris, sectors,
            {"site": site_id, "before": before, "after": after})
        ringkasan_rows.append({
            "site_id": site_id, "mocn_date": mocn_date.isoformat(),
            "before": f"{before[0]}..{before[1]}", "after": f"{after[0]}..{after[1]}",
            "before_terpangkas": windows["before_terpangkas"],
            "pass": counts.get("PASS", 0), "not_pass": counts.get("NOT PASS", 0),
            "belum": counts.get("belum", 0),
        })

    # Sheet Ringkasan di paling depan
    ring = book.create_sheet("Ringkasan", 0)
    ring["A1"] = f"Draf SSH — Partner {PARTNER_DIPAKAI} — dibuat {datetime.now():%Y-%m-%d %H:%M}"
    ring["A1"].font = TITLE_FONT
    ring["A2"] = (f"Window otomatis dari MOCN Date: After = MOCN Date..{sampai}, "
                  f"Before = sepanjang After (mentok {MAKS_BEFORE_HARI} hari), "
                  f"berakhir H-1 dari MOCN Date, dipangkas kalau lebih tua dari "
                  f"~{retensi_hari} hari ke belakang dari {sampai} (jangkauan "
                  "realistis PMOWS).")
    ring["A2"].font = NOTE_FONT
    head = ["Site", "MOCN Date", "Before", "After", "Before dipangkas",
            "PASS", "NOT PASS", "Belum dipetakan"]
    for index, text in enumerate(head, start=1):
        cell = ring.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for offset, item in enumerate(ringkasan_rows, start=5):
        ring.cell(offset, 1, item["site_id"]).font = BODY_FONT
        ring.cell(offset, 2, item["mocn_date"]).font = BODY_FONT
        ring.cell(offset, 3, item["before"]).font = BODY_FONT
        ring.cell(offset, 4, item["after"]).font = BODY_FONT
        cell = ring.cell(offset, 5, "ya" if item["before_terpangkas"] else "")
        cell.font = BODY_FONT
        if item["before_terpangkas"]:
            cell.fill = WARN_FILL
        ring.cell(offset, 6, item["pass"]).font = BODY_FONT
        ring.cell(offset, 7, item["not_pass"]).font = BODY_FONT
        ring.cell(offset, 8, item["belum"]).font = BODY_FONT
    for col, width in zip("ABCDEFGH", (22, 12, 24, 24, 14, 8, 10, 14)):
        ring.column_dimensions[col].width = width

    # Sheet Dilewati
    skip = book.create_sheet("Dilewati")
    skip["A1"] = "Site ZMG yang tidak masuk draf"
    skip["A1"].font = TITLE_FONT
    for index, text in enumerate(["Site", "Alasan"], start=1):
        cell = skip.cell(3, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for offset, item in enumerate(dilewati, start=4):
        skip.cell(offset, 1, item["site_id"]).font = BODY_FONT
        cell = skip.cell(offset, 2, item["alasan"])
        cell.font = BODY_FONT
        for column in (1, 2):
            skip.cell(offset, column).fill = WARN_FILL
    skip.column_dimensions["A"].width = 22
    skip.column_dimensions["B"].width = 60

    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out, ringkasan_rows, dilewati


def main() -> None:
    here = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="Draf SSH semua site ZMG, window Before/After otomatis dari MOCN Date")
    parser.add_argument("--archive", required=True)
    parser.add_argument("--contoh", required=True, metavar="PROFIL_ATAU_LAPORAN")
    parser.add_argument("--mapping", default=str(here / "kpi_mapping_4g.csv"))
    parser.add_argument("--plan", required=True, help="file SSH Task Plan (.xlsx)")
    parser.add_argument("--plan-sheet", default="SSH Sitelist")
    parser.add_argument("--sampai", default=None,
                        help="tanggal akhir window After, YYYY-MM-DD (default hari ini)")
    parser.add_argument("--tech", default="4G_XL")
    parser.add_argument("--grain", default="1d")
    parser.add_argument("--retensi-hari", type=int, default=RETENSI_HARI_DEFAULT,
                        help="batas mundur realistis data PMOWS, dalam hari "
                             f"(default {RETENSI_HARI_DEFAULT})")
    parser.add_argument("--siteref", default=None,
                        help="siteref (.parquet hasil siteref_tool.py, atau .xlsb) "
                             "sebagai sumber band untuk KPI per band")
    parser.add_argument("--out", default="Draf_SSH_ZMG.xlsx")
    args = parser.parse_args()

    sampai = (date.fromisoformat(args.sampai) if args.sampai else date.today())
    site_list, dilewati = load_zmg_plan(Path(args.plan), args.plan_sheet)
    print(f"{len(site_list)} site ZMG dengan MOCN Date, {len(dilewati)} dilewati.")

    from core.ssh import siteref_tool as siteref_tool
    lookup = siteref_tool.band_lookup(Path(args.siteref)) if args.siteref else {}
    if args.siteref:
        print(f"Siteref: {len(lookup):,} cell dengan band.")

    hasil = run(Path(args.archive), Path(args.contoh), Path(args.mapping),
                site_list, dilewati, sampai, args.tech, args.grain, Path(args.out),
                band_lookup=lookup, retensi_hari=args.retensi_hari)
    if hasil is None:
        return
    out, ringkasan, dilewati_akhir = hasil
    print(f"Selesai: {len(ringkasan)} site ditulis, {len(dilewati_akhir)} dilewati -> {out}")


if __name__ == "__main__":
    main()
