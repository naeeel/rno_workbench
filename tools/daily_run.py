# [F1] dipindah dari arsip_kpi_pmows/daily_run.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
daily_run.py — jalankan ingest + pemeriksaan tanpa membuka GUI
===============================================================

Dipakai lewat Task Scheduler. Alurnya:

    1. pindai folder inbox (rekursif)
    2. ingest tiap file — jenisnya dikenali otomatis (PMOWS vs SSV);
       file yang isinya sudah pernah masuk dilewati lewat fingerprint ledger
    3. periksa cakupan arsip: lubang tanggal, hari PARSIAL, file yang ditolak
    4. tulis laporan status ke <output>/status_YYYY-MM-DD.txt

Pengaturannya dibaca dari app_settings.json yang sama dengan GUI, jadi cukup
disetel sekali lewat GUI. Semua bisa ditimpa lewat argumen.

KODE KELUAR — supaya Task Scheduler bisa membedakan hasilnya:
    0  semua beres
    1  ada file yang ditolak, atau ada lubang tanggal
    2  gagal total (arsip/katalog tidak ada)

Contoh:
    python daily_run.py
    python daily_run.py --inbox "G:/Drive/PMOWS" --dry-run
    python daily_run.py --max-gap-days 3
"""

from __future__ import annotations

import argparse
import json
import sys
import traceback
from datetime import date, datetime
from pathlib import Path

import pandas as pd

APP_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(APP_DIR))

SETTINGS_PATH = APP_DIR / "app_settings.json"
DATA_SUFFIXES = {".csv", ".xlsx", ".xlsm", ".xlsb"}


def load_settings() -> dict:
    try:
        return json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


class Tee:
    """Tulis ke layar dan ke berkas laporan sekaligus."""

    def __init__(self, path: Path):
        self.lines: list[str] = []
        self.path = path

    def __call__(self, text: str = "") -> None:
        print(text)
        self.lines.append(text)

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text("\n".join(self.lines) + "\n", encoding="utf-8")


def scan_inbox(inbox: Path) -> list[Path]:
    if not inbox.exists():
        return []
    return sorted(p for p in inbox.rglob("*")
                  if p.suffix.lower() in DATA_SUFFIXES and not p.name.startswith("~$"))


def ingest_all(files: list[Path], catalog, archive: Path, siteref: Path | None,
               source: str, dry: bool, force: bool, prefer_ssv: bool, say) -> tuple:
    from core.archive import ingest as ingest
    from core.archive import ssv_reader as reader

    ok = failed = ssv_rows = 0
    total = len(files)
    for position, path in enumerate(files, start=1):
        # Backfill bisa berisi ratusan file; tanpa penanda posisi, proses yang
        # berjalan lama tidak bisa dibedakan dari proses yang macet.
        if total > 5:
            say(f"\n[{position}/{total}] {path.name}")
        try:
            if ingest.looks_like_ssv(path):
                say(f"\n=== {path.name}  [SSV]" if total <= 5 else "  [SSV]")
                batch = f"ssv-{pd.Timestamp.now(tz='UTC'):%Y%m%dT%H%M%S}"
                rows = 0
                for sheet, (tech, grain, width) in reader.SHEETS.items():
                    rows += reader.process_sheet(path, sheet, tech, grain, width,
                                                 catalog, archive, siteref,
                                                 batch, prefer_ssv, dry)
                ssv_rows += rows
                ok += 1
            else:
                if ingest.ingest_one(path, catalog, archive, siteref,
                                     source, dry, force, None):
                    ok += 1
                else:
                    failed += 1
        except Exception:
            failed += 1
            say(f"  [GAGAL] {path.name}")
            say(traceback.format_exc())
    return ok, failed, ssv_rows


def check_archive(archive: Path, max_gap_days: int, say) -> dict:
    from core.archive import query as pq

    if pq.archive_is_empty(archive):
        say("\nArsip masih kosong — belum ada satu pun file Parquet.")
        return {"empty": True, "gaps": 0, "partial": 0, "rejected": 0, "stale": []}

    connection = pq.connect(archive)
    try:
        coverage = connection.execute("""
            SELECT tech, grain,
                   MIN(date)::VARCHAR   AS lo,
                   MAX(date)::VARCHAR   AS hi,
                   COUNT(DISTINCT date) AS days
            FROM obs GROUP BY tech, grain ORDER BY tech, grain
        """).df()
        gaps = connection.execute("""
            WITH bounds AS (SELECT tech, grain, MIN(date) lo, MAX(date) hi
                            FROM obs GROUP BY tech, grain),
            calendar AS (SELECT b.tech, b.grain,
                                UNNEST(generate_series(b.lo, b.hi, INTERVAL 1 DAY))::DATE AS date
                         FROM bounds b)
            SELECT c.tech, c.grain, c.date::VARCHAR AS date FROM calendar c
            LEFT JOIN (SELECT DISTINCT tech, grain, date FROM obs) o
                   ON o.tech = c.tech AND o.grain = c.grain AND o.date = c.date
            WHERE o.date IS NULL ORDER BY 1, 2, 3
        """).df()
        partial = connection.execute("""
            SELECT tech, date::VARCHAR AS date, COUNT(DISTINCT hour) AS hours
            FROM obs WHERE grain = '1H'
            GROUP BY tech, date
            HAVING COUNT(DISTINCT hour) <> 24 ORDER BY tech, date
        """).df()
    finally:
        connection.close()

    say("\nCakupan arsip")
    say(coverage.to_string(index=False))

    say(f"\nLubang tanggal: {len(gaps)}")
    if len(gaps):
        say(gaps.to_string(index=False))

    say(f"\nHari belum penuh 24 jam: {len(partial)}")
    if len(partial):
        say(partial.to_string(index=False))
        say("  Hari seperti ini normal untuk tanggal berjalan; akan lengkap saat")
        say("  ditarik ulang besok. Kalau bertahan lebih dari sehari, tarikannya")
        say("  memang terpotong.")

    # Deteksi tarikan yang berhenti: tanggal terakhir tertinggal terlalu jauh.
    stale: list[str] = []
    today = date.today()
    for row in coverage.itertuples():
        behind = (today - date.fromisoformat(row.hi)).days
        if behind > max_gap_days:
            stale.append(f"{row.tech}/{row.grain} tertinggal {behind} hari "
                         f"(terakhir {row.hi})")
    if stale:
        say(f"\nTERTINGGAL (> {max_gap_days} hari):")
        for line in stale:
            say(f"  ! {line}")

    rejected = 0
    ledger = archive / "_ledger.jsonl"
    if ledger.exists():
        records = [json.loads(line) for line in
                   ledger.read_text(encoding="utf-8").splitlines()]
        bad = [r for r in records if r.get("status") == "rejected"]
        rejected = len(bad)
        say(f"\nLedger: {len(records)} entri, {rejected} ditolak")
        for record in bad[-10:]:
            say(f"  ! {record.get('file')}: {record.get('reason')}")

    return {"empty": False, "gaps": len(gaps), "partial": len(partial),
            "rejected": rejected, "stale": stale}


def main() -> None:
    settings = load_settings()
    parser = argparse.ArgumentParser(description="Ingest harian tanpa GUI")
    parser.add_argument("--archive", default=settings.get("archive"))
    parser.add_argument("--catalog", default=settings.get("catalog"))
    parser.add_argument("--inbox", default=settings.get("inbox"))
    parser.add_argument("--siteref", default=settings.get("siteref") or None)
    parser.add_argument("--output", default=settings.get("output") or str(APP_DIR / "output"))
    parser.add_argument("--source", default="daily_auto", choices=["daily_auto", "manual"])
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--prefer-ssv", action="store_true",
                        help="biarkan SSV menimpa tanggal yang sudah ada dari PMOWS")
    parser.add_argument("--backfill", action="store_true",
                        help="mode isi-ulang: proses semua file di inbox, jangan "
                             "peringatkan soal tanggal tertinggal")
    parser.add_argument("--max-gap-days", type=int, default=2,
                        help="peringatkan kalau tanggal terakhir tertinggal lebih dari ini")
    args = parser.parse_args()

    output = Path(args.output)
    say = Tee(output / f"status_{date.today():%Y-%m-%d}.txt")
    say(f"=== Ingest harian  {datetime.now():%Y-%m-%d %H:%M:%S}")

    if not args.archive or not args.catalog:
        say("[GAGAL] archive atau catalog belum disetel.")
        say("Setel sekali lewat GUI (tab Pengaturan -> Simpan), atau berikan "
            "--archive dan --catalog.")
        say.save()
        sys.exit(2)

    archive = Path(args.archive)
    catalog_path = Path(args.catalog)
    if not catalog_path.exists():
        say(f"[GAGAL] katalog tidak ada: {catalog_path}")
        say.save()
        sys.exit(2)

    archive.mkdir(parents=True, exist_ok=True)
    catalog = pd.read_parquet(catalog_path)
    siteref = Path(args.siteref) if args.siteref else None

    say(f"arsip   : {archive}")
    say(f"katalog : {catalog_path.name} ({len(catalog)} indikator)")
    say(f"inbox   : {args.inbox or '(tidak disetel)'}")
    if args.dry_run:
        say("MODE    : dry-run — tidak ada yang ditulis")

    ok = failed = ssv_rows = 0
    if args.inbox:
        files = scan_inbox(Path(args.inbox))
        say(f"\n{len(files)} file di inbox")
        if files:
            ok, failed, ssv_rows = ingest_all(
                files, catalog, archive, siteref, args.source,
                args.dry_run, args.force, args.prefer_ssv, say)
            say(f"\n{ok} diproses, {failed} gagal.")
            if ssv_rows:
                say(f"{ssv_rows:,} baris dari SSV (grain 1d dan BH).")
    else:
        say("\nInbox tidak disetel — hanya memeriksa arsip.")

    # Saat backfill, peringatan "TERTINGGAL" tidak bermakna — yang sedang
    # dimuat memang data lama.
    result = check_archive(archive, 10_000 if args.backfill else args.max_gap_days, say)

    problems = failed + result["rejected"] + result["gaps"] + len(result["stale"])
    say("\n" + ("SELESAI — tidak ada masalah." if not problems
                else f"SELESAI — {problems} hal perlu diperiksa (lihat tanda ! di atas)."))
    say.save()
    print(f"\n-> {say.path}")
    sys.exit(0 if not problems else 1)


if __name__ == "__main__":
    main()
