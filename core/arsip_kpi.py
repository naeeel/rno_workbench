"""
core/arsip_kpi.py — arsip KPI harian/jam dari hasil report PRS (F5). Tanpa tkinter.

Alur: inbox (CSV "Query Result" per sheet, atau zip berisi CSV) → DuckDB streaming → Parquet (zstd) → katalog batch.
Tidak memakai pandas untuk data (berkas bisa GB); DuckDB membaca CSV dan menulis Parquet langsung.

Tata letak (partisi hive):
    <root>/source=PRS/tech=4G|5G|4G_SEQ/grain=1d|1h/date=YYYY-MM-DD/part-<batch>.parquet
    <root>/_batch.csv                       katalog batch (satu baris per berkas CSV)
Skema baris (format LEBAR, satu kolom per counter, urut cell lalu waktu):
    waktu TIMESTAMP · ne · cell · local_cell · mode (FDD/TDD) · ne_func · integrity (0–1) · site (tag #TOWER# di nama NE)
    · ip · report · batch · <counter …> DOUBLE        (+ date dari partisi; kolom identitas lain apa adanya, snake_case)
Tarikan ulang untuk tanggal yang sama TIDAK ditolak: semua batch disimpan, saat query baris dari batch terbaru per
(report, ip, ne, local_cell, waktu) yang dipakai ("tarikan lebih baru menggantikan"); penggantian dicatat di katalog & log.
Retensi: grain 1h dihapus bila date < hari ini − N (default 90); 1d tidak pernah dihapus. Berkas mentah: <raw>/<tgl>/, 30 hari.
"""
from __future__ import annotations

import csv
import hashlib
import io
import re
import shutil
import threading
import time
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

from core.runtime import Dibatalkan, KontrakRusak

KATALOG = "_batch.csv"
KOLOM_KATALOG = ["batch", "waktu_masuk", "berkas", "sha256", "sumber", "ip", "report", "sheet", "tech", "grain",
                 "tgl_min", "tgl_max", "baris", "cell", "counter", "integrity_kurang", "detik", "mb_parquet", "status",
                 "catatan"]
_UNIT = re.compile(r"\((bit|ms|s|%|dBm|byte|packet|Mbps|kbps|Erl)\)$", re.I)
_ID = {"date": "waktu", "start time": "waktu", "time": "waktu", "enodeb name": "ne", "gnodeb name": "ne",
       "cell name": "cell", "localcell id": "local_cell", "local cell id": "local_cell", "nr cell id": "local_cell",
       "cell fdd tdd indication": "mode", "enodeb function name": "ne_func", "gnodeb function name": "ne_func",
       "integrity": "integrity"}
_NAMA = re.compile(r"^(?P<rep>.+?)(?:_IP(?P<ip>\d{2,3}))?(?:_\d+s_\d{8,10})?_Query_Result_\d+(?:\((?P<sheet>[^)]*)\))?$",
                   re.I)
TAG = r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})#"


# ── katalog ──────────────────────────────────────────────────────────────────
def katalog(root) -> list[dict]:
    p = Path(root) / KATALOG
    if not p.exists():
        return []
    with p.open(encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def _catat(root, row: dict) -> None:
    p = Path(root) / KATALOG
    baru = not p.exists()
    p.parent.mkdir(parents=True, exist_ok=True)
    if not baru:                                         # kepala lama (kolom lebih sedikit) → tulis ulang dengan kepala baru
        with p.open(encoding="utf-8", newline="") as f:
            kep = next(csv.reader(f), [])
        if kep != KOLOM_KATALOG:
            rows = katalog(root)
            with p.open("w", encoding="utf-8", newline="") as f:
                w = csv.DictWriter(f, fieldnames=KOLOM_KATALOG)
                w.writeheader()
                w.writerows({k: r.get(k, "") for k in KOLOM_KATALOG} for r in rows)
    with p.open("a", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=KOLOM_KATALOG)
        if baru:
            w.writeheader()
        w.writerow({k: row.get(k, "") for k in KOLOM_KATALOG})


def sha256(path, blok: int = 1 << 22) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(blok), b""):
            h.update(b)
    return h.hexdigest()


# ── kepala berkas ────────────────────────────────────────────────────────────
def kunci(nama: str) -> tuple[str, str, str]:
    """'4G_KPI_Daily_IP69_Query_Result_2026…(4G_KPI_Daily)' → (report '4G_KPI_Daily', ip '69', sheet '4G_KPI_Daily').
    Akhiran PRS cepat '_145s_1009203401' dibuang supaya preset yang sama = report yang sama."""
    m = _NAMA.match(Path(nama).stem)
    if not m:
        ip = re.search(r"IP[_-]?(\d{2,3})", nama)
        # ekspor manual 'RSSI_20261014_081953_5G' → 'RSSI_5G' (cap waktu unduh dibuang: report sama tiap hari)
        rep = re.sub(r"_\d{8}_\d{6}(?=_|$)", "", Path(nama).stem)
        return rep, ip.group(1) if ip else "", ""
    return m.group("rep"), m.group("ip") or "", m.group("sheet") or ""


def kepala(path) -> tuple[int, list[str], str]:
    """(indeks baris kepala, kolom asli, encoding) hasil report PRS: 'Date,'/'Start Time,' + eNodeB/gNodeB Name."""
    raw = Path(path).open("rb").read(1 << 16)
    for enc in ("utf-8-sig", "gbk", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    lines = text.splitlines()
    for i, l in enumerate(lines[:30]):
        s = l.lstrip("﻿")
        if re.match(r'"?(Date|Start Time|Time)"?,', s) and re.search(r"(eNodeB|gNodeB) Name", s):
            return i, next(csv.reader([s])), ("utf-8" if enc == "utf-8-sig" else enc)
    raise KontrakRusak(f"{Path(path).name}: bukan hasil report PRS (kepala 'Date,…eNodeB/gNodeB Name' tidak ada)")


def kepala_pmows(path) -> tuple[int, list[str], str]:
    """Kepala tarikan PMOWS: 'Time,…MOEntity…' (atau TowerID untuk tarikan level site)."""
    raw = Path(path).open("rb").read(1 << 16)
    text = raw.decode("utf-8-sig", errors="replace")
    for i, l in enumerate(text.splitlines()[:30]):
        if re.match(r'"?(Time|Start Time|Date)"?,', l) and re.search(r"MOEntity|TowerID", l):
            return i, next(csv.reader([l])), "utf-8"
    raise KontrakRusak(f"{Path(path).name}: bukan tarikan PMOWS (kepala 'Time,…MOEntity' tidak ada)")


def _peran_pmows(kolom: list[str]) -> tuple[dict, dict]:
    """PMOWS → (identitas {asli: baku}, indikator {asli: nama indikator ternormalisasi}). Dimensi memakai pola yang sama
    dengan ingest arsip lama (DIMENSION_PATTERNS) supaya nama kolom = nama indicator_name arsip lama (migrasi)."""
    from core.archive.ingest import COLUMN_ALIASES, DIMENSION_PATTERNS, normalize_indicator_name
    ident, cnt, dipakai = {}, {}, set()
    for c in kolom:
        bare = re.sub(r"^\([^)]*\)\s*", "", str(c)).strip()
        if re.match(r"^\(MSC", str(c), re.I):                 # '(MSC_SF)MO Entity Name' = Tower ID tarikan SF
            ident[c] = "msc"
            continue
        baku = next((v for p, v in DIMENSION_PATTERNS.items() if re.search(p, bare, flags=re.I)), None)
        if baku:
            ident[c] = {"time": "waktu", "entity": "cell"}.get(baku, baku)
            continue
        n = normalize_indicator_name(c)
        n = COLUMN_ALIASES.get(n, n)                          # F7-13: alias eksplisit arsip lama (mis. 4G_Cell_Downlink…)
        if n in dipakai:                                      # nama sama setelah normalisasi → kolom pertama dipakai
            continue
        dipakai.add(n)
        cnt[c] = n
    return ident, cnt


def waktu_tarik(path, nama: str, i_kepala: int, sumber: str = "PRS") -> str:
    """'YYYYmmddHHMMSSfff' dari nama '…_Query_Result_20261010205233138…', lalu 'Save Time :…' di pembuka, lalu (PMOWS:
    tanpa cap waktu) waktu berkas diunduh, lalu sekarang."""
    m = re.search(r"_Query_Result_(\d{14,17})", nama)
    if m:
        return m.group(1).ljust(17, "0")
    if sumber == "PMOWS":
        return f"{datetime.fromtimestamp(Path(path).stat().st_mtime):%Y%m%d%H%M%S%f}"[:17]
    with open(path, encoding="utf-8", errors="replace") as f:
        for _ in range(i_kepala):
            s = re.search(r"Save Time\s*:\s*(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})", f.readline())
            if s:
                return "".join(s.groups()) + "000"
    return f"{datetime.now():%Y%m%d%H%M%S%f}"[:17]


def total_records(path) -> int | None:
    """Angka di penutup 'Total N Records' (ekspor PRS ber-pembuka), None bila tidak ada."""
    with open(path, "rb") as f:
        f.seek(0, 2)
        f.seek(max(0, f.tell() - 256))
        m = re.search(rb"Total\s+(\d+)\s+Records", f.read())
    return int(m.group(1)) if m else None


def _peran(kolom: list[str]) -> tuple[dict, dict, str]:
    """→ (identitas {asli: nama baku}, counter {asli: nama tanpa satuan}, tech)."""
    ident, cnt = {}, {}
    for c in kolom:
        k = c.strip()
        if re.match(r"^[LN]\.|^VS\.", k):
            cnt[c] = _UNIT.sub("", k)
        else:
            ident[c] = _ID.get(k.lower(), re.sub(r"\W+", "_", k.lower()).strip("_"))
    low = {c.strip().lower() for c in kolom}
    tech = "4G_SEQ" if "sector equipment id" in low else ("5G" if "gnodeb name" in low else "4G")
    if tech == "4G_SEQ":     # F6 E: satu local cell bisa >1 sector equipment → kunci baris = '<lc>-<seqm>', lc_id = join ke 4G
        ident = {a: ("lc_id" if b == "local_cell" else b) for a, b in ident.items()}
    return ident, cnt, tech


def _q(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


def _lit(s: str) -> str:
    return "'" + str(s).replace("'", "''") + "'"


# ── ingest ───────────────────────────────────────────────────────────────────
def ingest_csv(path, root, log=print, cancel: threading.Event | None = None, nama_asli: str | None = None,
               tech_pmows: str | None = None) -> dict:
    """Satu CSV hasil report PRS ATAU tarikan PMOWS → Parquet per tanggal + baris katalog. Berkas sama (sha256) → lewat.
    PMOWS: tech dari isi berkas (inbox) — 2G / 4G_XL / 4G_SF / 5G; report = 'PMOWS_<tech>'."""
    import duckdb
    path, root = Path(path), Path(root)
    nama = nama_asli or path.name
    t0 = time.monotonic()
    h = sha256(path)
    lama = [r for r in katalog(root) if r["sha256"] == h and r["status"] == "aktif"]
    if lama:
        log(f"lewat {nama}: sudah diarsip (batch {lama[0]['batch']}, {lama[0]['waktu_masuk']})")
        return {"status": "lewat", "batch": lama[0]["batch"], "berkas": nama}
    try:
        i, kolom, enc = kepala(path)
        sumber = "PRS"
        ident, cnt, tech = _peran(kolom)
        report, ip, sheet = kunci(nama)
    except KontrakRusak:
        i, kolom, enc = kepala_pmows(path)                     # bukan PRS → coba PMOWS
        sumber = "PMOWS"
        ident, cnt = _peran_pmows(kolom)
        if tech_pmows is None:
            from core import inbox
            tech_pmows = inbox.detect(path).tech
        tech, ip, sheet = tech_pmows, "", ""
        report = f"PMOWS_{tech}"
    if not cnt:
        raise KontrakRusak(f"{nama}: tidak ada kolom counter/indikator")
    with path.open(encoding=enc, errors="replace") as f:
        contoh = [next(f, "") for _ in range(i + 6)][i + 1:]
    # F8-3: hanya nilai berbentuk tanggal — berkas kecil (< 5 baris) memasukkan penutup 'Total N Records' ke contoh
    nilai_waktu = [v for v in (r.split(",", 1)[0].strip('"') for r in contoh if r.strip())
                   if re.match(r"\d{4}-\d{2}-\d{2}", v)]
    grain_teks = "1h" if any(len(v) > 10 and not v.endswith(("00:00:00", " 00:00")) for v in nilai_waktu) \
        or (sumber == "PRS" and any(len(v) > 10 for v in nilai_waktu)) else "1d"
    # batch = <waktu tarikan>_<waktu ingest ns>_<hash>: urutan string = urutan tarikan, jadi berkas lama yang baru
    # dimasukkan belakangan TIDAK menimpa tarikan yang lebih baru
    batch = f"{waktu_tarik(path, nama, i, sumber)}_{time.time_ns()}_{h[:8]}"
    stage = root / "_staging" / batch
    stage.mkdir(parents=True, exist_ok=True)
    sel = []
    for asli, baku in ident.items():
        if baku == "waktu":
            sel.append(f"TRY_CAST({_q(asli)} AS TIMESTAMP) AS waktu")
        elif baku == "integrity":
            sel.append(f"TRY_CAST(REPLACE({_q(asli)}, '%', '') AS DOUBLE) / 100 AS integrity")
        elif baku == "mode":
            sel.append(f"REPLACE({_q(asli)}, 'CELL_', '') AS mode")
        else:
            sel.append(f"{_q(asli)} AS {_q(baku)}")
    ne_asli = next((a for a, b in ident.items() if b == "ne"), None)
    if ne_asli:
        sel.append(f"NULLIF(regexp_extract({_q(ne_asli)}, '{TAG}', 1), '') AS site")
    if sumber == "PMOWS":                                    # kunci baris seragam dengan PRS: ne = cell, local_cell = ''
        cell_asli = next((a for a, b in ident.items() if b == "cell"), None)
        msc_asli = next((a for a, b in ident.items() if b == "msc"), None)
        if cell_asli is None:
            raise KontrakRusak(f"{nama}: kolom MOEntity tidak ada")
        sel += [f"{_q(cell_asli)} AS ne", "'' AS local_cell",
                (f"NULLIF(TRIM({_q(msc_asli)}), '') AS site" if msc_asli else "NULL::VARCHAR AS site"),
                "NULL::DOUBLE AS integrity"]
        ident = {**ident, "_ne": "ne", "_lc": "local_cell"}
    if sumber == "PRS" and tech == "4G_SEQ":
        lc = next((a for a, b in ident.items() if b == "lc_id"), None)
        sq = next((a for a, b in ident.items() if b == "sector_equipment_id"), None)
        eb = next((a for a, b in ident.items() if b == "enodeb_id_configured_with_sector_equipment"), None)
        # kunci baris = local cell + sector equipment + eNodeB ID: tarikan nyata 14 Okt — eNodeB yang pindah ID di tengah
        # hari (SUM-LA-LIW-0020: 690288 Integrity 87% dan 850490 12%) muncul dua kali untuk sector equipment yang sama
        sel += [f"CONCAT_WS('-', {_q(lc) if lc else 'NULL'}, {_q(sq)}{', ' + _q(eb) if eb else ''}) AS local_cell"]
        if "cell" not in ident.values():
            sel.append("NULL::VARCHAR AS cell")
        ident = {**ident, "_lc": "local_cell", "_cell": "cell"}
    # F8-3: kolom report memuat judul sub-report — 'ZMG_Harian(4G_TA)' & 'ZMG_Harian(4G_RSSI)' sama-sama 4G pada cell yang
    # sama; tanpa ini kunci terbaru (report, ip, ne, local_cell, waktu) membuang salah satunya
    rep_kol = f"{report}({sheet})" if sheet else report
    sel += [f"'{ip}' AS ip", f"{_lit(rep_kol)} AS report", f"'{batch}' AS batch"]
    sel += [f"TRY_CAST(REPLACE({_q(a)}, ',', '') AS DOUBLE) AS {_q(b)}" for a, b in cnt.items()]
    urut = ", ".join(x for x in ("cell", "local_cell", "waktu") if x in ident.values())
    con = duckdb.connect()
    stop = threading.Event()
    if cancel is not None:                       # Batal menghentikan COPY yang sedang berjalan
        def jaga():
            while not stop.wait(0.2):
                if cancel.is_set():
                    con.interrupt()
                    return
        threading.Thread(target=jaga, daemon=True).start()
    try:
        # pembuka (nama report / Save Time / User Name) dilewati skip; penutup 'Total N Records' = baris satu kolom →
        # null_padding, lalu dibuang oleh WHERE waktu IS NOT NULL
        src = (f"read_csv({_lit(path.as_posix())}, header=true, skip={i}, all_varchar=true, delim=',', quote='\"', "
               f"escape='\"', null_padding=true, strict_mode=false, "
               f"encoding='{'utf-8' if enc.startswith('utf') else 'latin-1'}')")
        con.execute(f"CREATE TEMP VIEW src AS SELECT {', '.join(sel)} FROM {src}")
        tahap1 = stage / "_1"
        tahap1.mkdir(parents=True, exist_ok=True)
        con.execute(f"""COPY (SELECT *, CAST(waktu AS DATE) AS date FROM src WHERE waktu IS NOT NULL)
                        TO '{tahap1.as_posix()}/d.parquet' (FORMAT PARQUET, COMPRESSION ZSTD)""")
        # counter yang semua nilainya bulat → BIGINT (nilai identik, ±17% lebih kecil), lalu zstd level 9, urut cell+waktu
        p1 = f"read_parquet('{tahap1.as_posix()}/d.parquet')"
        cek = ", ".join(f"bool_and({_q(c)} IS NULL OR ({_q(c)} = round({_q(c)}) AND abs({_q(c)}) < 9e15))"
                        for c in cnt.values())
        bulat = [c for c, ok in zip(cnt.values(), con.execute(f"SELECT {cek} FROM {p1}").fetchone()) if ok]
        # grain dari ISI data (berkas hourly bisa terurut per jam → baris awal semua 00:00): >1 jam berbeda, atau >1 baris
        # per cell-hari = 1h; selain itu teks waktu (PRS 'YYYY-MM-DD HH:MM' satu jam tetap 1h)
        nj, maks = con.execute(f"SELECT (SELECT COUNT(DISTINCT hour(waktu)) FROM {p1}), "
                               f"(SELECT MAX(c) FROM (SELECT COUNT(*) c FROM {p1} GROUP BY ne, local_cell, date))").fetchone()
        # teks waktu tanggal saja ('2026-10-13', hasil PRS DAY) = 1d walau ada baris ganda per cell-hari
        hanya_tgl = bool(nilai_waktu) and all(len(v.strip()) == 10 for v in nilai_waktu)
        grain = "1d" if hanya_tgl and (nj or 0) <= 1 else ("1h" if (nj or 0) > 1 or (maks or 0) > 1 else grain_teks)
        if sumber == "PMOWS" and (nj or 0) > 1 and (maks or 0) == 1:
            grain = "bh"          # F7-13: tarikan BH PMOWS — 1 baris per cell per hari, jam sibuk tersebar (= BH arsip lama)
        rep = (" REPLACE (" + ", ".join(f"CAST({_q(c)} AS BIGINT) AS {_q(c)}" for c in bulat) + ")") if bulat else ""
        con.execute(f"""COPY (SELECT *{rep} FROM {p1} ORDER BY {urut})
                        TO '{stage.as_posix()}' (FORMAT PARQUET, COMPRESSION ZSTD, COMPRESSION_LEVEL 9,
                        PARTITION_BY (date), OVERWRITE_OR_IGNORE true)""")
        shutil.rmtree(tahap1, ignore_errors=True)
        # F10-3: ASM (4G_SEQ) — local_cell = LC-sector equipment-eNodeB ID (kunci baris); jumlah cell = (eNodeB, LocalCell) unik
        kc = "(ne, lc_id)" if tech == "4G_SEQ" and "lc_id" in ident.values() else "(ne, local_cell)"
        st = con.execute(f"""SELECT COUNT(*), COUNT(DISTINCT {kc}) FILTER (WHERE ne IS NOT NULL),
                                    MIN(date)::VARCHAR, MAX(date)::VARCHAR,
                                    COUNT(*) FILTER (WHERE integrity < 1)
                             FROM read_parquet('{stage.as_posix()}/**/*.parquet', hive_partitioning = true)""").fetchone() \
            if "local_cell" in ident.values() and sumber == "PRS" else con.execute(
                f"""SELECT COUNT(*), COUNT(DISTINCT ne), MIN(date)::VARCHAR, MAX(date)::VARCHAR, 0
                    FROM read_parquet('{stage.as_posix()}/**/*.parquet', hive_partitioning = true)""").fetchone() \
            if sumber == "PMOWS" else con.execute(
                f"""SELECT COUNT(*), NULL, MIN(date)::VARCHAR, MAX(date)::VARCHAR, NULL
                    FROM read_parquet('{stage.as_posix()}/**/*.parquet', hive_partitioning = true)""").fetchone()
    except duckdb.InterruptException:
        shutil.rmtree(stage, ignore_errors=True)
        raise Dibatalkan(f"{nama}: dibatalkan saat konversi") from None
    finally:
        stop.set()
        con.close()
    baris, ncell, tmin, tmax, kurang = st
    if not baris:
        shutil.rmtree(stage, ignore_errors=True)
        raise KontrakRusak(f"{nama}: tidak ada baris bertanggal")
    total = total_records(path)
    if total is not None and total != baris:     # penutup PRS 'Total N Records' = cek kelengkapan berkas
        shutil.rmtree(stage, ignore_errors=True)
        raise KontrakRusak(f"{nama}: {baris:,} baris terbaca, penutup berkas menyebut Total {total:,} Records — "
                           "berkas terpotong? unduh ulang")
    mb = 0.0
    tujuan = root / f"source={sumber}" / f"tech={tech}" / f"grain={grain}"
    for d in sorted(stage.glob("date=*")):
        dst = tujuan / d.name
        dst.mkdir(parents=True, exist_ok=True)
        for k, f in enumerate(sorted(d.glob("*.parquet"))):
            target = dst / f"part-{batch}{'' if k == 0 else f'-{k}'}.parquet"
            shutil.move(str(f), str(target))
            mb += target.stat().st_size / 1e6
    shutil.rmtree(stage, ignore_errors=True)
    # tarikan lebih baru untuk report/IP/grain & tanggal yang sama → catat (tidak ditolak, tidak dihapus)
    ganti = [r["batch"] for r in katalog(root) if r["status"] == "aktif" and r["report"] == report and r["ip"] == ip
             and r["sheet"] == sheet and r["grain"] == grain and r["tgl_min"] <= tmax and r["tgl_max"] >= tmin]
    catatan = f"menggantikan (untuk cell yang sama) batch {', '.join(ganti)}" if ganti else ""
    row = dict(batch=batch, waktu_masuk=f"{datetime.now():%Y-%m-%d %H:%M:%S}", berkas=nama, sha256=h, sumber=sumber,
               ip=ip, report=report, sheet=sheet, tech=tech, grain=grain, tgl_min=tmin, tgl_max=tmax, baris=baris,
               cell=ncell or "", counter=len(cnt), integrity_kurang=kurang or 0, detik=f"{time.monotonic() - t0:.1f}", mb_parquet=f"{mb:.2f}",
               status="aktif", catatan=catatan)
    _catat(root, row)
    if not ip and sumber == "PRS":
        log(f"{nama}: IP server tidak tercantum di nama berkas — beri nama report berakhiran _IP69/_IP197 di PRS")
    log(f"arsip {nama}: {sumber} {tech} {grain}" + (f" IP{ip or '?'}" if sumber == "PRS" else "")
        + f" {report}{'/' + sheet if sheet else ''} · {tmin}{'' if tmin == tmax else ' s/d ' + tmax} · "
        f"{baris:,} baris{' (cell × sector equipment)' if tech == '4G_SEQ' else ''}, {ncell or '?'} cell, {len(cnt)} counter · "
        f"Integrity<100% {kurang or 0} baris · "
        f"{mb:.1f} MB · {row['detik']} s" + (f" · {catatan}" if catatan else ""))
    return {**row, "status": "masuk", "counter": list(cnt.values())}


#: F8-3: judul sub-report yang dikenal (template harian ZMG_Harian + template lama) → keterangan rute (log)
SUB_REPORT = {"4G_TA": "4G", "4G_RSSI": "4G", "RSSI": "4G", "4G_ASM": "4G_SEQ", "ASM": "4G_SEQ", "5G_TA": "5G",
              "5G_RSSI": "5G", "5G": "5G", "Subreport 1": "?", "4G_Workable": "4G"}


def xlsx_prs(path) -> list[str]:
    """Sheet .xlsx yang berupa hasil report PRS (kepala 'Date/Start Time/Time,…eNodeB/gNodeB Name' di ≤30 baris pertama;
    ekspor Excel PRS = satu sheet per sub-report, nama sheet = judul sub-report). [] bila bukan."""
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(str(path))
    except Exception:  # noqa: BLE001 — bukan workbook / terkunci
        return []
    out = []
    for nm in wb.sheet_names:
        rows = wb.get_sheet_by_name(nm).to_python(nrows=30)
        if any(r and str(r[0]).strip() in ("Date", "Start Time", "Time") and
               any(re.fullmatch(r"(eNodeB|gNodeB) Name", str(x).strip()) for x in r) for r in rows):
            out.append(nm)
    return out


def _xlsx_ke_csv(path: Path, sheet: str, dst: Path) -> None:
    """Satu sheet hasil PRS → CSV setara ekspor CSV PRS (pembuka & penutup apa adanya). Tanggal: 'YYYY-MM-DD' bila semua jam
    00:00 (report DAY), selain itu 'YYYY-MM-DD HH:MM'; Integrity numerik (0–1) → 'NN%'."""
    import datetime as _dt
    from python_calamine import CalamineWorkbook
    rows = CalamineWorkbook.from_path(str(path)).get_sheet_by_name(sheet).to_python()
    hi = next(i for i, r in enumerate(rows[:30]) if r and str(r[0]).strip() in ("Date", "Start Time", "Time"))
    kep = [str(x).strip() for x in rows[hi]]
    i_int = kep.index("Integrity") if "Integrity" in kep else -1
    waktu = [r[0] for r in rows[hi + 1:] if r and isinstance(r[0], (_dt.datetime, _dt.date))]
    harian = all(not isinstance(w, _dt.datetime) or (w.hour == 0 and w.minute == 0) for w in waktu)

    def sel(v, j):
        if isinstance(v, _dt.datetime):
            return v.strftime("%Y-%m-%d") if harian else v.strftime("%Y-%m-%d %H:%M")
        if isinstance(v, _dt.date):
            return v.strftime("%Y-%m-%d")
        if j == i_int and isinstance(v, (int, float)):
            return f"{v * 100:g}%" if v <= 1 else f"{v:g}%"
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return "" if v is None else str(v)
    with dst.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        for r in rows[:hi]:
            f.write(",".join(str(x) for x in r if str(x) != "").strip() + "\n")
        w.writerow(kep)
        for r in rows[hi + 1:]:
            if not r or all(x in ("", None) for x in r):
                continue
            if not isinstance(r[0], (_dt.datetime, _dt.date)):          # penutup 'Total N Records' dsb.
                f.write(str(r[0]) + "\n")
                continue
            w.writerow([sel(v, j) for j, v in enumerate(r)])


def zip_prs(path) -> list[str]:
    """Anggota zip yang berupa hasil report PRS (dicek dari kepala, bukan nama); [] bila bukan."""
    out = []
    try:
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if not n.lower().endswith(".csv"):
                    continue
                with z.open(n) as f:
                    head = f.read(1 << 15).decode("utf-8-sig", errors="replace").splitlines()[:30]
                if any(re.match(r'"?(Date|Start Time|Time)"?,', l) and re.search(r"(eNodeB|gNodeB) Name", l) for l in head):
                    out.append(n)
    except zipfile.BadZipFile:
        return []
    return out


def ingest(path, root, raw_dir=None, log=print, cancel: threading.Event | None = None, pindahkan: bool = False,
           workable_dir=None, tech_pmows: str | None = None) -> list[dict]:
    """CSV atau zip berisi CSV. Zip diekstrak per anggota ke folder sementara (streaming) lalu dihapus.
    raw_dir: salinan berkas asli ke <raw_dir>/<YYYY-MM-DD>/ (pindahkan=True → dipindah dari inbox).
    workable_dir: CSV yang memuat counter Workable lengkap ikut disalin ke sana (tab Workable, sumber PRS)."""
    from core.workable_prs import WAJIB
    path = Path(path)
    hasil = []

    def salin(csv_path, r):
        if workable_dir and r.get("status") == "masuk" and not set(WAJIB) - set(r.get("counter", [])):
            Path(workable_dir).mkdir(parents=True, exist_ok=True)
            shutil.copy2(csv_path, Path(workable_dir) / r["berkas"])
    if path.suffix.lower() in (".xlsx", ".xlsm"):           # F8-3: ekspor Excel PRS — satu sheet per sub-report
        sheets = xlsx_prs(path)
        if not sheets:
            raise KontrakRusak(f"{path.name}: workbook tanpa sheet hasil report PRS")
        rep, ip, _ = kunci(path.name)
        cap = re.search(r"_Query_Result_(\d{14,17})", path.stem)
        cap = cap.group(1) if cap else f"{datetime.fromtimestamp(path.stat().st_mtime):%Y%m%d%H%M%S%f}"[:17]
        tmp = Path(root) / "_staging" / f"xlsx_{datetime.now():%H%M%S%f}"
        tmp.mkdir(parents=True, exist_ok=True)
        try:
            for sh in sheets:
                if cancel is not None and cancel.is_set():
                    raise Dibatalkan(f"{path.name}: dibatalkan")
                nama = f"{rep}{'_IP' + ip if ip else ''}_Query_Result_{cap}({sh}).csv"
                dst = tmp / re.sub(r'[\\/:*?"<>|]', "_", nama)
                _xlsx_ke_csv(path, sh, dst)
                hasil.append(ingest_csv(dst, root, log, cancel, nama_asli=nama))
                salin(dst, hasil[-1])
                dst.unlink(missing_ok=True)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    elif path.suffix.lower() == ".zip":
        tmp = Path(root) / "_staging" / f"zip_{datetime.now():%H%M%S%f}"
        tmp.mkdir(parents=True, exist_ok=True)
        try:
            with zipfile.ZipFile(path) as z:
                csvs = [n for n in z.namelist() if n.lower().endswith(".csv")]
                if not csvs:
                    raise KontrakRusak(f"{path.name}: zip tanpa CSV")
                for n in csvs:
                    if cancel is not None and cancel.is_set():
                        raise Dibatalkan(f"{path.name}: dibatalkan")
                    dst = tmp / Path(n).name
                    with z.open(n) as a, dst.open("wb") as b:
                        shutil.copyfileobj(a, b, 1 << 22)
                    hasil.append(ingest_csv(dst, root, log, cancel, nama_asli=Path(n).name))
                    salin(dst, hasil[-1])
                    dst.unlink(missing_ok=True)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    else:
        hasil.append(ingest_csv(path, root, log, cancel, tech_pmows=tech_pmows))
        salin(path, hasil[-1])
    if raw_dir is not None:
        d = Path(raw_dir) / f"{date.today():%Y-%m-%d}"
        d.mkdir(parents=True, exist_ok=True)
        (shutil.move if pindahkan else shutil.copy2)(str(path), str(d / path.name))
    return hasil


# ── retensi ──────────────────────────────────────────────────────────────────
def retensi_hourly(root, hari: int = 90, hari_ini: date | None = None, log=print) -> list[Path]:
    """Hapus partisi grain=1h dengan date < hari ini − hari. Daily (1d) tidak disentuh."""
    batas = (hari_ini or date.today()) - timedelta(days=hari)
    hapus = []
    for d in Path(root).glob("source=*/tech=*/grain=1h/date=*"):
        try:
            tgl = date.fromisoformat(d.name.split("=", 1)[1])
        except ValueError:
            continue
        if tgl < batas:
            shutil.rmtree(d, ignore_errors=True)
            hapus.append(d)
    if hapus:
        log(f"retensi hourly {hari} hari: {len(hapus)} partisi tanggal < {batas} dihapus")
    return hapus


def bersihkan_raw(raw_dir, hari: int = 30, hari_ini: date | None = None, log=print) -> list[Path]:
    batas = (hari_ini or date.today()) - timedelta(days=hari)
    hapus = []
    for d in Path(raw_dir).glob("????-??-??"):
        try:
            if date.fromisoformat(d.name) < batas:
                shutil.rmtree(d, ignore_errors=True)
                hapus.append(d)
        except ValueError:
            continue
    if hapus:
        log(f"berkas mentah > {hari} hari dihapus: {len(hapus)} folder tanggal")
    return hapus


# ── kompaksi & busy hour ─────────────────────────────────────────────────────
#: penentu busy hour per cell (hari 31–90 hourly): jam dengan nilai tertinggi; yang pertama ada di data dipakai
BH_DRIVER = ("L.Traffic.User.Avg", "N.User.RRCConn.Avg")
_KUNCI = "report, ip, ne, local_cell, waktu"


def _terbaru(src: str) -> str:
    """Baris dari batch terbaru per (report, ip, ne, local_cell, waktu); baris kembar (kompaksi terputus) jadi satu."""
    return (f"SELECT * EXCLUDE (rn) FROM (SELECT *, row_number() OVER (PARTITION BY {_KUNCI} ORDER BY batch DESC) AS rn "
            f"FROM {src}) WHERE rn = 1")


def _src(files_hive=(), files_flat=()) -> str:
    """Gabung berkas partisi date=… (tanggal dari folder) dan berkas bulanan/kompak (kolom date di dalam berkas)."""
    parts = []
    if files_hive:
        lst = ", ".join(_lit(Path(f).as_posix()) for f in files_hive)
        # hive membaca semua segmen k=v di path → source/tech/grain dibuang, hanya date yang dipakai
        parts.append(f"SELECT COLUMNS(c -> c NOT IN ('source', 'tech', 'grain', 'month')) "
                     f"FROM read_parquet([{lst}], hive_partitioning = true, union_by_name = true)")
    if files_flat:
        lst = ", ".join(_lit(Path(f).as_posix()) for f in files_flat)
        parts.append(f"SELECT * FROM read_parquet([{lst}], hive_partitioning = false, union_by_name = true)")
    return "(" + " UNION ALL BY NAME ".join(parts) + ")"


def _tulis_aman(con, sql: str, dst: Path, sumber: list[Path], log, ket: str) -> None:
    """Tulis ke <dst>.tmp → rename → hapus sumber. Terputus sebelum rename: .tmp dibuang saat start berikutnya;
    sesudah rename: baris kembar sementara, disatukan oleh _terbaru() dan dirapikan kompaksi berikutnya."""
    tmp = dst.with_name(dst.name + ".tmp")
    con.execute(f"COPY ({sql}) TO {_lit(tmp.as_posix())} (FORMAT PARQUET, COMPRESSION ZSTD, COMPRESSION_LEVEL 9)")
    tmp.replace(dst)
    for s in sumber:
        if s.resolve() == dst.resolve():
            continue
        if s.is_dir():
            shutil.rmtree(s, ignore_errors=True)
        else:
            s.unlink(missing_ok=True)
    log(ket)


def _umur(d: Path, hari_ini: date) -> int | None:
    try:
        return (hari_ini - date.fromisoformat(d.name.split("=", 1)[1])).days
    except ValueError:
        return None


def kompaksi(root, hari_ini: date | None = None, penuh: int = 30, simpan: int = 90, log=print,
             cancel: threading.Event | None = None) -> dict:
    """Saat start/idle. Daily: bulan yang sudah lewat → satu berkas month=YYYY-MM. Hourly: umur ≤ penuh → satu berkas per
    hari; umur penuh+1..simpan → hanya busy hour per cell (kolom bh_driver); > simpan → dihapus. Aman bila terputus."""
    import duckdb
    root = Path(root)
    hari_ini = hari_ini or date.today()
    hasil = {"bulan": 0, "hari": 0, "bh": 0, "hapus": 0}
    for t in root.rglob("*.parquet.tmp"):               # sisa kompaksi yang terputus sebelum rename
        t.unlink(missing_ok=True)
    if not root.exists():
        return hasil
    con = duckdb.connect()
    try:
        for gdir in sorted(root.glob("source=*/tech=*/grain=1d")):
            bulan_ini = f"{hari_ini:%Y-%m}"
            per_bulan: dict[str, list[Path]] = {}
            for d in gdir.glob("date=*"):
                m = d.name[5:12]
                if m < bulan_ini:
                    per_bulan.setdefault(m, []).append(d)
            for m, dirs in sorted(per_bulan.items()):
                if cancel is not None and cancel.is_set():
                    return hasil
                mdir = gdir / f"month={m}"
                lama = sorted(mdir.glob("*.parquet")) if mdir.exists() else []
                hive = [f for d in dirs for f in d.glob("*.parquet")]
                if not hive:
                    continue
                mdir.mkdir(parents=True, exist_ok=True)
                dst = mdir / f"part-c-{time.time_ns()}.parquet"
                try:
                    _tulis_aman(con, _terbaru(_src(hive, lama)) + " ORDER BY cell, local_cell, waktu", dst, dirs + lama, log,
                                f"kompaksi daily {gdir.parent.name[5:]} {m}: {len(dirs)} tanggal, {len(hive) + len(lama)} berkas → 1")
                    hasil["bulan"] += 1
                except duckdb.Error as e:
                    log(f"kompaksi daily {m} dilewati: {e}")
        for gdir in sorted(root.glob("source=*/tech=*/grain=1h")):
            for d in sorted(gdir.glob("date=*")):
                if cancel is not None and cancel.is_set():
                    return hasil
                u = _umur(d, hari_ini)
                if u is None:
                    continue
                if u > simpan:
                    shutil.rmtree(d, ignore_errors=True)
                    hasil["hapus"] += 1
                    continue
                files = sorted(d.glob("*.parquet"))
                if not files:
                    continue
                src = _src((), files)
                try:
                    if u > penuh:
                        if len(files) == 1 and files[0].name.startswith("part-bh-"):
                            continue                     # sudah diringkas ke busy hour
                        kol = {r[0] for r in con.execute(f"DESCRIBE SELECT * FROM {src}").fetchall()}
                        drv = next((c for c in BH_DRIVER if c in kol), None)
                        t = _terbaru(src)
                        sib = sorted((gdir.parent.parent / "tech=4G" / "grain=1h" / d.name).glob("*.parquet")) \
                            if gdir.parent.name == "tech=4G_SEQ" and "lc_id" in kol else []
                        s4 = _src((), sib) if sib else ""
                        if sib and BH_DRIVER[0] in {r[0] for r in con.execute(f"DESCRIBE SELECT * FROM {s4}").fetchall()}:
                            # F6 E: ASM (CellSectorEQUIP) tanpa counter user → BH = jam user terbanyak cell 4G yang sama
                            drv = f"{BH_DRIVER[0]} (cell 4G)"
                            sql = (f"WITH t AS ({t}), b AS (SELECT ip, ne, local_cell AS lc_id, "
                                   f"arg_max(waktu, {_q(BH_DRIVER[0])}) AS bh FROM ({_terbaru(s4)}) "
                                   f"WHERE {_q(BH_DRIVER[0])} IS NOT NULL GROUP BY ip, ne, local_cell) "
                                   f"SELECT t.*{' EXCLUDE (bh_driver)' if 'bh_driver' in kol else ''}, "
                                   f"CASE WHEN b.bh IS NOT NULL THEN '{drv}' END AS bh_driver "
                                   f"FROM t LEFT JOIN b ON b.ip = t.ip AND b.ne = t.ne AND b.lc_id = CAST(t.lc_id AS VARCHAR) "
                                   f"WHERE b.bh IS NULL OR t.waktu = b.bh ORDER BY ne, local_cell, waktu")
                        elif drv:
                            sql = (f"WITH t AS ({t}), b AS (SELECT ip, ne, local_cell, arg_max(waktu, {_q(drv)}) AS bh "
                                   f"FROM t WHERE {_q(drv)} IS NOT NULL GROUP BY ip, ne, local_cell) "
                                   f"SELECT t.* EXCLUDE (bh_driver), CASE WHEN b.bh IS NOT NULL THEN '{drv}' END AS bh_driver "
                                   f"FROM t LEFT JOIN b USING (ip, ne, local_cell) WHERE b.bh IS NULL OR t.waktu = b.bh "
                                   f"ORDER BY cell, local_cell, waktu") if "bh_driver" in kol else (
                                  f"WITH t AS ({t}), b AS (SELECT ip, ne, local_cell, arg_max(waktu, {_q(drv)}) AS bh "
                                  f"FROM t WHERE {_q(drv)} IS NOT NULL GROUP BY ip, ne, local_cell) "
                                  f"SELECT t.*, CASE WHEN b.bh IS NOT NULL THEN '{drv}' END AS bh_driver "
                                  f"FROM t LEFT JOIN b USING (ip, ne, local_cell) WHERE b.bh IS NULL OR t.waktu = b.bh "
                                  f"ORDER BY cell, local_cell, waktu")
                        else:                            # tanpa penentu (mis. 5G RSSI) → disimpan utuh, ditandai
                            sql = f"SELECT *, NULL::VARCHAR AS bh_driver FROM ({t}) ORDER BY cell, local_cell, waktu" \
                                if "bh_driver" not in kol else f"{t} ORDER BY cell, local_cell, waktu"
                        _tulis_aman(con, sql, d / f"part-bh-{time.time_ns()}.parquet", files, log,
                                    f"busy hour {gdir.parent.name[5:]} {d.name[5:]} (umur {u} hari): "
                                    + (f"1 jam/cell menurut {drv}" if drv else "tanpa penentu BH — disimpan utuh"))
                        hasil["bh"] += 1
                    elif len(files) > 1:
                        _tulis_aman(con, _terbaru(src) + " ORDER BY cell, local_cell, waktu",
                                    d / f"part-c-{time.time_ns()}.parquet", files, lambda *_: None, "")
                        hasil["hari"] += 1
                except duckdb.Error as e:
                    log(f"kompaksi hourly {d.name} dilewati: {e}")
    finally:
        con.close()
    if any(hasil.values()):
        log(f"kompaksi arsip: {hasil['bulan']} bulan daily digabung, {hasil['hari']} hari hourly digabung, "
            f"{hasil['bh']} hari diringkas ke busy hour, {hasil['hapus']} hari hourly > {simpan} hari dihapus")
    return hasil


# ── baca ─────────────────────────────────────────────────────────────────────
def berkas(root, tech: str = "4G", grain: str = "1d", sumber: str = "PRS") -> tuple[list[Path], list[Path]]:
    pola = Path(root) / f"source={sumber}" / f"tech={tech}" / f"grain={grain}"
    hive = sorted(pola.glob("date=*/*.parquet")) if grain == "1d" else []
    flat = sorted(pola.glob("month=*/*.parquet")) if grain == "1d" else []
    if grain in ("1h", "bh"):                            # berkas hourly/BH tidak memuat kolom date → hive dari folder
        hive = sorted(pola.glob("date=*/*.parquet"))
    return hive, flat


#: kolom identitas arsip (selain itu = counter PRS / indikator PMOWS)
IDENT = {"waktu", "date", "ip", "ne", "local_cell", "cell", "mode", "ne_func", "integrity", "site", "report", "batch",
         "month", "msc", "band", "operator", "vendor", "system", "txrx_mode", "cluster", "date_part", "hour_part",
         "bh_driver", "source", "tech", "grain", "lc_id", "sector_equipment_id",
         "enodeb_id_configured_with_sector_equipment"}


def view(con, root, tech: str = "4G", grain: str = "1d", nama: str = "prs", sumber: str = "PRS") -> list[str]:
    """Buat view `<nama>` di koneksi DuckDB: satu baris per (waktu, ip, ne, local_cell) — baris dari batch terbaru per
    report, lalu counter digabung lintas report (nilai counter yang sama identik di semua report). → daftar counter.
    sumber='PMOWS': ne = MOEntity, local_cell = '', counter = indikator PMOWS (nama ternormalisasi)."""
    hive, flat = berkas(root, tech, grain, sumber)
    if not hive and not flat:
        raise FileNotFoundError(f"arsip {sumber} {tech} {grain} kosong "
                                f"({Path(root) / f'source={sumber}' / f'tech={tech}' / f'grain={grain}'})")
    src = _src(hive, flat)
    kol = [r[0] for r in con.execute(f"DESCRIBE SELECT * FROM {src}").fetchall()]
    cnt = [c for c in kol if (re.match(r"^[LN]\.|^VS\.", c) if sumber == "PRS" else c not in IDENT)]
    kunci_ = ["waktu", "date", "ip", "ne", "local_cell"]
    ident = [c for c in kol if c not in cnt and c not in kunci_ + ["report", "batch", "integrity", "month"]]
    con.execute(f"CREATE OR REPLACE TEMP VIEW {nama}_terbaru AS {_terbaru(src)}")
    agg = ", ".join([f"ANY_VALUE({_q(c)}) AS {_q(c)}" for c in ident] + ["MIN(integrity) AS integrity"]
                    + [f"MAX({_q(c)}) AS {_q(c)}" for c in cnt])
    con.execute(f"""CREATE OR REPLACE TEMP VIEW {nama} AS
        SELECT {', '.join(kunci_)}, {agg} FROM {nama}_terbaru GROUP BY {', '.join(kunci_)}""")
    return cnt


def ukuran(root) -> dict:
    """MB per (tech, grain) — untuk kartu & benchmark."""
    out: dict = {}
    for f in Path(root).glob("source=*/tech=*/grain=*/*=*/*.parquet"):
        k = (f.parts[-4].split("=")[1], f.parts[-3].split("=")[1])
        out[k] = out.get(k, 0) + f.stat().st_size / 1e6
    return out


# ── migrasi arsip PMOWS lama (format panjang) → store bersama (format lebar) ─
_GRAIN_LAMA = {"1H": "1h", "1h": "1h", "1d": "1d", "1D": "1d", "BH": "bh"}   # F7-13: BH ikut dimigrasi


def batal_batch(root, batch: str, log=print) -> dict:
    """[F7-14] Batalkan satu batch di store bersama: berkas part-<batch>*.parquet dihapus; berkas kompak (bulan / hari /
    BH) yang memuat baris batch itu ditulis ulang tanpa baris tersebut; katalog → status 'batal'. Tidak bisa dikembalikan."""
    import duckdb
    root = Path(root)
    hapus, tulis, baris = [], [], 0
    con = duckdb.connect()
    try:
        for f in sorted(root.glob("source=*/tech=*/grain=*/*=*/*.parquet")):
            if f.name.startswith(f"part-{batch}"):
                baris += con.execute(f"SELECT COUNT(*) FROM read_parquet({_lit(f.as_posix())})").fetchone()[0]
                f.unlink()
                hapus.append(f)
                continue
            if f.name.startswith(("part-c-", "part-bh-")):
                n = con.execute(f"SELECT COUNT(*) FILTER (WHERE batch = {_lit(batch)}) FROM read_parquet({_lit(f.as_posix())})"
                                ).fetchone()[0]
                if n:
                    baris += n
                    awal = "part-c-" if f.name.startswith("part-c-") else "part-bh-"
                    dst = f.with_name(f"{awal}{time.time_ns()}.parquet")
                    _tulis_aman(con, f"SELECT * FROM read_parquet({_lit(f.as_posix())}) WHERE batch <> {_lit(batch)}",
                                dst, [f], lambda *_: None, "")
                    tulis.append(dst)
        for d in {f.parent for f in hapus}:
            if d.exists() and not any(d.iterdir()):
                d.rmdir()
    finally:
        con.close()
    kat = katalog(root)
    if any(r["batch"] == batch for r in kat):
        for r in kat:
            if r["batch"] == batch:
                r["status"] = "batal"
        with (root / KATALOG).open("w", encoding="utf-8", newline="") as fh:
            w = csv.DictWriter(fh, fieldnames=KOLOM_KATALOG)
            w.writeheader()
            w.writerows({k: r.get(k, "") for k in KOLOM_KATALOG} for r in kat)
    log(f"batch {batch} dibatalkan: {baris:,} baris, {len(hapus)} berkas dihapus, {len(tulis)} berkas kompak ditulis ulang")
    return dict(rows_removed=baris, partitions=len(hapus) + len(tulis))


def kunci_arsip_lama(arsip_lama, log=print) -> int:
    """[F7-14] Arsip PMOWS lama → read-only (TIDAK dihapus): atribut read-only per berkas + penanda _READONLY.txt; ingest
    lama menolak menulis. → jumlah berkas yang dikunci (0 bila arsip tidak ada)."""
    import os
    import stat
    lama = Path(arsip_lama)
    if not lama.exists():
        return 0
    n = 0
    for f in lama.rglob("*"):
        if f.is_file():
            os.chmod(f, stat.S_IREAD | stat.S_IRGRP | stat.S_IROTH)
            n += 1
    m = lama / "_READONLY.txt"
    if not m.exists():
        m.write_text(f"Arsip PMOWS lama read-only sejak {datetime.now():%Y-%m-%d %H:%M} (F7-14). Semua pembaca memakai store "
                     "bersama (kpi_archive); tarikan baru hanya ke sana. Jangan dihapus - riwayat & cadangan." + chr(10),
                     encoding="utf-8")
        os.chmod(m, stat.S_IREAD)
    log(f"arsip PMOWS lama {lama}: {n} berkas read-only (tidak dihapus)")
    return n


def migrasi_pmows(arsip_lama, root, dry_run: bool = True, log=print) -> list[dict]:
    """Sekali jalan. Arsip lama: <arsip>/tech=…/grain=1H|1d|…/date=…/*.parquet, satu baris per (waktu, entity, indikator).
    → source=PMOWS/tech/grain=1h|1d/date/part-migrasi-….parquet, satu baris per (waktu, cell), satu kolom per indikator.
    Batch migrasi = '00000000000000000_migrasi' (paling tua) → tarikan baru untuk tanggal yang sama selalu menang.
    Grain lain (15m/1W/1M) dilewati dan dilaporkan. dry_run=True: hanya hitung. Arsip lama TIDAK dihapus."""
    import duckdb
    lama, root = Path(arsip_lama), Path(root)
    laporan: list[dict] = []
    if not lama.exists():
        log(f"migrasi PMOWS: arsip lama {lama} tidak ada — tidak ada yang dimigrasi")
        return laporan
    con = duckdb.connect()
    try:
        for gdir in sorted(lama.glob("tech=*/grain=*")):
            tech, g0 = gdir.parent.name[5:], gdir.name[6:]
            dirs = sorted(d for d in gdir.glob("date=*") if any(d.glob("*.parquet")))
            r = dict(tech=tech, grain_lama=g0, grain=_GRAIN_LAMA.get(g0, ""), tanggal=len(dirs), baris_panjang=0,
                     baris_lebar=0, cell=0, indikator=0, mb=0.0, status="")
            if not r["grain"]:
                r["status"] = "dilewati (grain tidak diarsip di store bersama)"
                laporan.append(r)
                continue
            if not dirs:
                continue
            src = f"read_parquet({_lit((gdir / 'date=*' / '*.parquet').as_posix())}, hive_partitioning = true, union_by_name = true)"
            kol = {x[0] for x in con.execute(f"DESCRIBE SELECT * FROM {src}").fetchall()}
            n, nl, nc, ni = con.execute(f"SELECT COUNT(*), COUNT(DISTINCT (time, entity)), COUNT(DISTINCT entity), "
                                        f"COUNT(DISTINCT indicator_name) FROM {src}").fetchone()
            r.update(baris_panjang=n, baris_lebar=nl, cell=nc, indikator=ni)
            if dry_run:
                r["status"] = "dry-run"
                laporan.append(r)
                continue
            dims = [c for c in ("msc", "band", "operator", "vendor", "system", "txrx_mode", "cluster") if c in kol]
            site = ("COALESCE(CAST(ANY_VALUE(site_id) AS VARCHAR), NULLIF(CAST(ANY_VALUE(msc) AS VARCHAR), ''))"
                    if "site_id" in kol else ("NULLIF(CAST(ANY_VALUE(msc) AS VARCHAR), '')" if "msc" in kol
                                              else "NULL::VARCHAR"))
            batch = "00000000000000000_migrasi"
            out = root / "source=PMOWS" / f"tech={tech}" / f"grain={r['grain']}"
            for d in dirs:
                f = d / "*.parquet"
                piv = (f"PIVOT (SELECT time, entity, indicator_name, value FROM read_parquet({_lit(f.as_posix())}, "
                       f"union_by_name = true)) ON indicator_name USING first(value) GROUP BY time, entity")
                meta = (f"SELECT time, entity, {site} AS site" + "".join(f", ANY_VALUE({_q(c)}) AS {_q(c)}" for c in dims)
                        + f" FROM read_parquet({_lit(f.as_posix())}, union_by_name = true) GROUP BY time, entity")
                tujuan = out / d.name
                tujuan.mkdir(parents=True, exist_ok=True)
                dst = tujuan / "part-migrasi.parquet"
                con.execute(f"""COPY (SELECT CAST(m.time AS TIMESTAMP) AS waktu, m.entity AS cell, m.entity AS ne,
                                 '' AS local_cell, m.* EXCLUDE (time, entity), NULL::DOUBLE AS integrity, '' AS ip,
                                 'PMOWS_{tech}' AS report, '{batch}' AS batch, p.* EXCLUDE (time, entity)
                                 FROM ({meta}) m JOIN ({piv}) p USING (time, entity) ORDER BY cell, waktu)
                                 TO {_lit(dst.as_posix())} (FORMAT PARQUET, COMPRESSION ZSTD, COMPRESSION_LEVEL 9)""")
                r["mb"] += dst.stat().st_size / 1e6
            tgl = sorted(d.name[5:] for d in dirs)
            _catat(root, dict(batch=batch, waktu_masuk=f"{datetime.now():%Y-%m-%d %H:%M:%S}", berkas=f"migrasi {gdir}",
                              sha256=f"migrasi-{tech}-{g0}", sumber="PMOWS", ip="", report=f"PMOWS_{tech}", sheet="",
                              tech=tech, grain=r["grain"], tgl_min=tgl[0], tgl_max=tgl[-1], baris=nl, cell=nc,
                              counter=ni, integrity_kurang=0, detik="", mb_parquet=f"{r['mb']:.2f}", status="aktif",
                              catatan="migrasi sekali dari arsip PMOWS lama (format panjang)"))
            r["status"] = "dimigrasi"
            laporan.append(r)
    finally:
        con.close()
    for r in laporan:
        log(f"migrasi PMOWS {r['tech']} {r['grain_lama']}: {r['status']} · {r['tanggal']} tanggal · "
            f"{r['baris_panjang']:,} baris panjang → {r['baris_lebar']:,} baris lebar · {r['cell']:,} cell · "
            f"{r['indikator']} indikator" + (f" · {r['mb']:.1f} MB" if r["mb"] else ""))
    return laporan


# ── kalender cakupan ─────────────────────────────────────────────────────────
#: retensi server (keputusan F5): PRS scheduled report maks 30 file; PMOWS hourly ±7 hari, daily ±1 bulan (dugaan)
RETENSI_SERVER = {("PRS", "1d"): 30, ("PRS", "1h"): 30, ("PMOWS", "1d"): 30, ("PMOWS", "1h"): 7}
#: retensi yang belum dikonfirmasi (ditandai "(dugaan)" di daftar tarik ulang sampai hasil uji retensi PMOWS masuk)
RETENSI_DUGAAN = {"PMOWS"}


def cakupan(root, dari: date, sampai: date, pmows_archive=None, penuh: int = 30) -> tuple[list[str], dict, list[str]]:
    """Kalender: (kunci kolom, {tanggal: {kunci: (status, teks)}}, daftar tarik ulang).
    status: PASS · partial (Integrity < 100% / cell < 95% acuan / jam < 24) · BH (hourly diringkas) · kosong.
    Acuan cell = jumlah cell terbanyak pada tanggal lain di rentang yang sama (per kunci)."""
    import duckdb
    root = Path(root)
    con = duckdb.connect()
    kal: dict = {}
    kunci_: list[str] = []
    try:
        for gdir in sorted(root.glob("source=*/tech=*/grain=*")):
            sumber, tech, grain = gdir.parent.parent.name[7:], gdir.parent.name[5:], gdir.name[6:]
            hive, flat = berkas(root, tech, grain, sumber)
            if not hive and not flat:
                continue
            k = f"{sumber} {tech} {grain}"
            kunci_.append(k)
            src = _src(hive, flat)
            q = (f"SELECT date, COUNT(DISTINCT (ne, local_cell)), COUNT(*) FILTER (WHERE integrity < 1), "
                 f"COUNT(DISTINCT hour(waktu)), COUNT(*) FROM {src} WHERE date BETWEEN ? AND ? GROUP BY date")
            rows = con.execute(q, [dari, sampai]).fetchall()
            acuan = max((r[1] for r in rows), default=0)
            for d, ncell, kurang, jam, nbaris in rows:
                umur = (date.today() - d).days
                if grain == "1h" and umur > penuh and nbaris <= ncell * 1.05:
                    st, teks = "BH", f"BH {ncell} cell"
                elif kurang or ncell < 0.95 * acuan or (grain == "1h" and jam < 24):
                    alasan = ([f"Integrity<100% {kurang}"] if kurang else []) + \
                             ([f"cell {ncell}/{acuan}"] if ncell < 0.95 * acuan else []) + \
                             ([f"{jam} jam"] if grain == "1h" and jam < 24 else [])
                    st, teks = "partial", "partial " + " · ".join(alasan)
                else:
                    st, teks = "PASS", f"PASS {ncell} cell"
                kal.setdefault(d, {})[k] = (st, teks)
        if pmows_archive and Path(pmows_archive).exists():
            # F7-12: arsip PMOWS lama hanya ditampilkan untuk tanggal yang BELUM ada di store bersama (belum dimigrasi /
            # belum ditulis ganda) — selebihnya kolom 'PMOWS <tech> <grain>' store sudah mewakili
            for tdir in sorted(Path(pmows_archive).glob("tech=*/grain=*")):
                tech, g0 = tdir.parent.name[5:], tdir.name[6:]
                k_store = f"PMOWS {tech} {_GRAIN_LAMA.get(g0, g0.lower())}"
                k = f"PMOWS-lama {tech} {g0.lower()} (belum di store)"
                ada = False
                for ddir in tdir.glob("date=*"):
                    try:
                        d = date.fromisoformat(ddir.name[5:])
                    except ValueError:
                        continue
                    if dari <= d <= sampai and any(ddir.glob("*.parquet")) and k_store not in kal.get(d, {}):
                        kal.setdefault(d, {})[k] = ("PASS", "ada (arsip lama saja)")
                        ada = True
                if ada:
                    kunci_.append(k)
    finally:
        con.close()
    tarik = []
    hari = [dari + timedelta(days=i) for i in range((sampai - dari).days + 1)]
    for k in kunci_:
        sumber, _, grain = k.split(" ")[:3]
        sumber = sumber.replace("-lama", "")
        ret = RETENSI_SERVER.get((sumber, "1h" if grain.lower() == "1h" else "1d"), 0)
        for d in hari:
            umur = (date.today() - d).days
            if umur < 1 or umur > ret:
                continue
            st, teks = kal.get(d, {}).get(k, ("kosong", "—"))
            if st == "kosong" or (st == "partial" and umur <= 2):
                dg = " (dugaan)" if sumber in RETENSI_DUGAAN else ""
                tarik.append(f"{k} {d}: {teks if st != 'kosong' else 'kosong'} → "
                             + ("unduh ulang hasil scheduled report dari server PRS" if sumber == "PRS"
                                else f"tarik PMOWS (retensi server {ret} hari{dg})") + f" (sisa ±{ret - umur} hari{dg})")
    return kunci_, kal, tarik


# ── disk & proyeksi ──────────────────────────────────────────────────────────
def disk(root) -> tuple[float, float, float]:
    """(total GB, terpakai GB, bebas GB) drive tempat arsip."""
    p = Path(root)
    while not p.exists() and p != p.parent:
        p = p.parent
    u = shutil.disk_usage(p)
    return u.total / 1e9, u.used / 1e9, u.free / 1e9


#: F7-5 (user 14 Okt): peringatan bila sisa disk < kebutuhan N hari ke depan (proyeksi) atau < DISK_MIN_GB
DISK_HARI, DISK_MIN_GB = 60, 10.0


def ketahanan_disk(root, penuh: int = 30, simpan: int = 90, hari: int = DISK_HARI, pj: dict | None = None,
                   wholenet=None, tugas: dict | None = None) -> dict:
    """Kebutuhan GB untuk `hari` ke depan dan perkiraan berapa hari sisa disk cukup. Hanya tech/grain yang benar-benar
    diarsip (proyeksi bukan 'perkiraan'): daily bertambah gb_hari per hari; hourly bertambah gb_hari per hari sampai
    keadaan tetap gb_tetap (dikurangi ukuran sekarang), lalu berhenti tumbuh (retensi)."""
    tot, pakai, bebas = disk(root)
    pj = proyeksi(root, penuh, simpan, wholenet, tugas) if pj is None else pj
    uk = ukuran(root) if Path(root).exists() else {}
    laju = []                                            # (GB per hari, sisa kapasitas sampai keadaan tetap | None)
    for k, v in pj.items():
        # F8-6: tugas terjadwal nyata dihitung walau belum pernah diarsip (perkiraan byte/counter); tanpa daftar tugas:
        # hanya yang sudah diarsip (F7)
        if "gb_hari" not in v or (v.get("perkiraan") and not v.get("tugas")):
            continue
        if "gb_bulan" in v:
            laju.append((v["gb_hari"], None))
        else:
            laju.append((v["gb_hari"], max(0.0, v.get("gb_tetap", 0) - uk.get(k, 0) / 1000)))

    def butuh(d: float) -> float:
        return sum(r * d if cap is None else min(r * d, cap) for r, cap in laju)
    cukup = None
    if butuh(36500) > bebas:                              # habis dalam 100 tahun → cari harinya (bisection)
        lo, hi = 0.0, 36500.0
        for _ in range(60):
            mid = (lo + hi) / 2
            lo, hi = (mid, hi) if butuh(mid) <= bebas else (lo, mid)
        cukup = int(lo + 1e-6)
    return dict(total=tot, pakai=pakai, bebas=bebas, hari=hari, kebutuhan=butuh(hari), cukup_hari=cukup,
                laju_hari=sum(r for r, cap in laju if cap is None or cap > 0), n_sumber=len(laju))


def peringatan_disk(root, penuh: int = 30, simpan: int = 90, hari: int = DISK_HARI, wholenet=None,
                    tugas: dict | None = None) -> str | None:
    k = ketahanan_disk(root, penuh, simpan, hari, wholenet=wholenet, tugas=tugas)
    if k["bebas"] < DISK_MIN_GB or k["bebas"] < k["kebutuhan"]:
        return (f"WARNING disk arsip {Path(root).anchor or root}: sisa {k['bebas']:.1f} GB < "
                + (f"{DISK_MIN_GB:g} GB" if k["bebas"] < DISK_MIN_GB else
                   f"proyeksi pemakaian {hari} hari ke depan ({k['kebutuhan']:.1f} GB)")
                + (f" — cukup ±{k['cukup_hari']} hari" if k["cukup_hari"] is not None else "")
                + " — kurangi retensi hourly atau pindahkan arsip KPI (Pengaturan)")
    return None


#: lingkup penuh untuk proyeksi (keputusan F5): daily all network 4G Huawei, hourly area kerja IP197
#: F6 E (hygiene mentah): ASM 8 antena per sector equipment; 5G TA 16 indeks / 5G RSSI 2 counter.
#: F7-6: jumlah cell 5G dihitung dari whole-network NR yang dimuat dan objek ASM harian dari tarikan yang sudah diarsip
#: (lingkup()); angka di bawah hanya cadangan bila sumber itu belum ada (ditandai dugaan).
LINGKUP = {("4G", "1d"): (344_221, 1, 88), ("4G", "1h"): (163_591, 24, 31),
           ("4G_SEQ", "1h"): (163_591, 24, 8), ("4G_SEQ", "1d"): (163_591, 1, 8),
           ("5G", "1d"): (40_000, 1, 16), ("5G", "1h"): (40_000, 24, 2)}
LINGKUP_DUGAAN = {("5G", "1d"), ("5G", "1h"), ("4G_SEQ", "1d")}
_NR_CACHE: dict = {}


def hitung_nr(wholenet_dir) -> dict | None:
    """Cell & gNodeB 5G dari NR_Cell_WholeNetwork_*.csv (per IP) — di-cache per (berkas, mtime). None bila tidak ada."""
    if not wholenet_dir or not Path(wholenet_dir).is_dir():
        return None
    fs = sorted(f for f in Path(wholenet_dir).glob("*.csv") if re.match(r"NR_", f.name, re.I))
    if not fs:
        return None
    key = tuple((str(f), f.stat().st_mtime) for f in fs)
    if key not in _NR_CACHE:
        from core.prs import xml_builder as B
        per = {}
        for f in fs:
            try:
                e = B.load_export(f)
            except (ValueError, OSError):
                continue
            if e.tech == "5G":
                per[e.ip or f.stem] = (len(e.rows), len({r[0] for r in e.rows}))
        _NR_CACHE.clear()
        _NR_CACHE[key] = per
    per = _NR_CACHE[key]
    return dict(cell=sum(c for c, _ in per.values()), gnodeb=sum(g for _, g in per.values()), per_ip=per) if per else None


_LTE_CACHE: dict = {}


def hitung_lte(wholenet_dir) -> dict | None:
    """[F8-6] Cell 4G dari LTE_Cell_WholeNet*.csv (per IP) — di-cache per (berkas, mtime); berkas ±190 MB → panggil di latar."""
    if not wholenet_dir or not Path(wholenet_dir).is_dir():
        return None
    fs = sorted(f for f in Path(wholenet_dir).glob("*.csv") if re.match(r"LTE_", f.name, re.I))
    if not fs:
        return None
    key = tuple((str(f), f.stat().st_mtime) for f in fs)
    if key not in _LTE_CACHE:
        from core.prs import xml_builder as B
        per = {}
        for f in fs:
            try:
                e = B.load_export(f)
            except (ValueError, OSError):
                continue
            if e.tech == "4G":
                per[e.ip or f.stem] = (len(e.rows), len({r[0] for r in e.rows}))
        _LTE_CACHE.clear()
        _LTE_CACHE[key] = per
    per = _LTE_CACHE[key]
    return dict(cell=sum(c for c, _ in per.values()), enodeb=sum(g for _, g in per.values()), per_ip=per) if per else None


def lte_siap(wholenet_dir) -> bool:
    if not wholenet_dir or not Path(wholenet_dir).is_dir():
        return False
    fs = sorted(f for f in Path(wholenet_dir).glob("*.csv") if re.match(r"LTE_", f.name, re.I))
    return bool(fs) and tuple((str(f), f.stat().st_mtime) for f in fs) in _LTE_CACHE


def nr_siap(wholenet_dir) -> bool:
    """hitung_nr sudah di-cache untuk berkas NR yang ada (aman dipanggil di thread UI)."""
    if not wholenet_dir or not Path(wholenet_dir).is_dir():
        return False
    fs = sorted(f for f in Path(wholenet_dir).glob("*.csv") if re.match(r"NR_", f.name, re.I))
    return bool(fs) and tuple((str(f), f.stat().st_mtime) for f in fs) in _NR_CACHE


def lingkup(root, wholenet_dir=None, tugas: dict | None = None, lte: bool = True) -> tuple[dict, set, dict]:
    """(lingkup proyeksi {(tech, grain): (objek, baris/hari, counter)}, kunci yang masih dugaan, keterangan sumber).
    F8-6: tugas = {(tech, grain): counter} dari XML yang benar-benar dijadwalkan (scheduled.tugas_terjadwal) → HANYA kunci itu
    yang diproyeksikan, counter dari template; objek: 4G dari whole-network LTE (lte=True & sudah/boleh dihitung), 5G dari
    NR, ASM dari tarikan yang diarsip; selain itu cadangan LINGKUP (dugaan). tugas=None → semua kunci LINGKUP (perilaku F7)."""
    lk, dug, ket = dict(LINGKUP), set(LINGKUP_DUGAAN), {}
    if lte:
        l4 = hitung_lte(wholenet_dir)
        if l4:
            for g in ("1d", "1h"):
                _, j, n = LINGKUP[("4G", g)]
                lk[("4G", g)] = (l4["cell"], j, n)
            ket[("4G", "1d")] = ket[("4G", "1h")] = (f"{l4['cell']:,} cell / {l4['enodeb']:,} eNodeB dari whole-network LTE ("
                    + ", ".join(f"IP{ip} {c:,}" for ip, (c, _) in sorted(l4["per_ip"].items())) + ")")
    nr = hitung_nr(wholenet_dir)
    if nr:
        for g in ("1d", "1h"):
            _, j, n = LINGKUP[("5G", g)]
            lk[("5G", g)] = (nr["cell"], j, n)
            dug.discard(("5G", g))
        ket[("5G", "1d")] = ket[("5G", "1h")] = (f"{nr['cell']:,} cell / {nr['gnodeb']:,} gNodeB dari whole-network NR ("
                     + ", ".join(f"IP{ip} {c:,}" for ip, (c, _) in sorted(nr["per_ip"].items())) + ")")
    seq = [r for r in katalog(root) if r.get("tech") == "4G_SEQ" and r.get("grain") == "1d" and r.get("status") == "aktif"]
    if seq:
        akhir = max(r["tgl_max"] for r in seq)
        # F10-3: objek ASM = baris per hari (cell × sector equipment); kolom 'cell' katalog kini = (eNodeB, LocalCell) unik
        n = sum(int(int(r.get("baris") or 0) / max(1, (date.fromisoformat(r["tgl_max"]) - date.fromisoformat(r["tgl_min"])).days + 1))
                for r in seq if r["tgl_max"] == akhir)
        if n:
            lk[("4G_SEQ", "1d")] = (n, 1, 8)
            dug.discard(("4G_SEQ", "1d"))
            ket[("4G_SEQ", "1d")] = f"{n:,} objek ASM (sector equipment) dari tarikan {akhir}"
    if tugas is not None:
        lk = {k: (lk.get(k, (LINGKUP.get(("4G", k[1]), (0, 1, 0))[0], 24 if k[1] == "1h" else 1, 0))[0],
                  24 if k[1] == "1h" else 1, n) for k, n in tugas.items()}
        dug = {k for k in dug if k in lk}
    return lk, dug, ket


def proyeksi(root, penuh: int = 30, simpan: int = 90, wholenet=None, tugas: dict | None = None, lte: bool = True) -> dict:
    """Byte per counter per baris dari batch yang benar-benar diarsip (per tech, grain) × lingkup penuh (lingkup(): 5G dari
    whole-network). → {(tech, grain): dict(b_counter, gb_hari, gb_bulan | gb_tetap, perkiraan, dugaan, lingkup, sumber)}.
    Hourly = keadaan tetap 'penuh' hari utuh + sisa hari busy hour (≈ 1/24 baris)."""
    lk, dug, ket = lingkup(root, wholenet, tugas, lte)
    out = {}
    agg: dict = {}
    for r in katalog(root):
        try:
            k = (r["tech"], r["grain"])
            n, mb, c = int(r["baris"]), float(r["mb_parquet"]), int(r.get("counter") or 0)
        except (ValueError, KeyError):
            continue
        if n and c and mb:
            a = agg.setdefault(k, [0.0, 0.0])
            a[0] += mb * 1e6
            a[1] += n * c
    # tech/grain di lingkup yang belum pernah diarsip: byte/counter perkiraan = rata-rata yang sudah terukur (cadangan 1,5 B)
    ukur = [byte / nc for byte, nc in agg.values() if nc]
    b_kira = sum(ukur) / len(ukur) if ukur else 1.5
    for k in lk:
        if k not in agg:
            agg[k] = None
    for k, v in agg.items():
        b = v[0] / v[1] if v else b_kira
        if k in lk:
            cell, jam, cnt = lk[k]
            gb_hari = cell * jam * cnt * b / 1e9
            d = dict(b_counter=b, gb_hari=gb_hari, perkiraan=not v, dugaan=k in dug, lingkup=cell,
                     sumber=ket.get(k, ""), tugas=tugas is not None, counter=cnt)
            if k[1] == "1d":
                d["gb_bulan"] = gb_hari * 30
            else:
                d["gb_tetap"] = gb_hari * penuh + gb_hari / 24 * (simpan - penuh)
            out[k] = d
        else:
            out[k] = dict(b_counter=b)
    return out
