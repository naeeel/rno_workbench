# [F1] dipindah dari cluster_siteref_toolkit/tools/tracker_sync.py; hanya baris import yang diubah
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tracker_sync.py — rekonsiliasi siteref terhadap ZMG XLSMART Tracker

MASALAH YANG DIPECAHKAN
-----------------------
Tracker adalah sumber kebenaran organisasi: daftar cluster, tanggal MOCN,
jumlah site. Siteref adalah sumber kebenaran teknis yang dipakai app untuk
lookup. Keduanya bergerak sendiri-sendiri, dan tidak ada satu pun mekanisme
yang memberi tahu ketika keduanya mulai berbeda.

Akibatnya baru ketahuan saat sudah telat: cluster baru masuk tracker, kamu
memproses tanpanya; tanggal MOCN bergeser, vendor before/after di siteref jadi
basi; cluster di-rename, label di output tidak cocok lagi dengan laporan.

Skrip ini membuat selisih itu terlihat SEBELUM diproses.

KENAPA SNAPSHOT, BUKAN TARIK LANGSUNG
-------------------------------------
Builder dan pipeline harus reproducible. Kalau builder menarik tracker secara
live saat build, hasil build hari ini dan besok bisa berbeda tanpa ada yang
berubah di sisi kamu — dan golden master akan gagal karena alasan yang bukan
salahmu. Jadi: snapshot dulu ke CSV lokal bertanggal, pipeline membaca file
lokal, dan pembaruan snapshot adalah keputusan sadar.

PEMAKAIAN
---------
    # 1. ambil snapshot roster (butuh internet, sekali sehari/seminggu)
    py tracker_sync.py snapshot

    # 2. bandingkan dengan siteref
    py tracker_sync.py check --siteref final/safe_siteref_cell_level.csv

    # batasi ke area tertentu
    py tracker_sync.py check --siteref ... --area Jabo

Snapshot disimpan sebagai config/cluster_roster_YYYYMMDD.csv, dan
config/cluster_roster_latest.csv menunjuk yang terbaru. Tanggalnya sengaja
ada di nama file supaya kamu selalu tahu roster tanggal berapa yang dipakai.
"""

from __future__ import annotations

import argparse
import csv
import io
import os
import re
import sys
from datetime import datetime, date
from pathlib import Path

import pandas as pd

SHEET_ID = "1-Y5f_NLz7RkUa4DATFq-vhpY3D1IqzHmxElQ2MJZ09k"
GID_SSH_SUMMARY = "622793273"

HERE = Path(__file__).resolve().parent
CONFIG = HERE / "config"

# Header SSH SUMMARY tidak di baris 1 — ada judul blok di atasnya.
HEADER_MARKER = "Cluster"

# Bulan Indonesia -> nomor, untuk kolom MOCN Date ('24-Jul-25', '17-Agu-25').
_BULAN = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "may": 5,
          "jun": 6, "jul": 7, "agu": 8, "aug": 8, "sep": 9, "okt": 10,
          "oct": 10, "nov": 11, "des": 12, "dec": 12}


def parse_tanggal(s):
    """'24-Jul-25' / '17-Agu-25' -> date. Kosong atau tak terbaca -> None."""
    s = str(s or "").strip()
    if not s or s == "-":
        return None
    m = re.match(r"^(\d{1,2})-([A-Za-z]{3})-(\d{2,4})$", s)
    if not m:
        return None
    d, mon, y = m.groups()
    mm = _BULAN.get(mon.lower())
    if not mm:
        return None
    y = int(y)
    return date(2000 + y if y < 100 else y, mm, int(d))


# ---------------------------------------------------------------------------
# Snapshot
# ---------------------------------------------------------------------------

def fetch_sheet_csv(sheet_id, gid):
    """Ambil satu tab sebagai CSV lewat endpoint ekspor Google Sheets.

    Hanya bekerja kalau sheet-nya bisa dibaca tanpa login. Kalau nanti aksesnya
    dibatasi, ganti fungsi ini dengan pembacaan file yang kamu unduh manual —
    sisa skrip tidak perlu berubah.
    """
    import urllib.request
    url = (f"https://docs.google.com/spreadsheets/d/{sheet_id}"
           f"/gviz/tq?tqx=out:csv&gid={gid}")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read().decode("utf-8", errors="replace")


def parse_ssh_summary(raw_csv):
    """Ambil baris cluster dari tab SSH SUMMARY.

    Baris header dicari berdasarkan ISI ('Cluster', 'Area', ...), bukan posisi,
    karena baris judul di atasnya bisa bertambah/berkurang kapan saja.
    """
    rows = list(csv.reader(io.StringIO(raw_csv)))
    hdr_i = None
    for i, r in enumerate(rows[:40]):
        cells = [str(c).strip() for c in r]
        if HEADER_MARKER in cells and "Area" in cells:
            hdr_i = i
            break
    if hdr_i is None:
        raise SystemExit("Baris header SSH SUMMARY tidak ditemukan — "
                         "struktur tab mungkin berubah.")

    hdr = [str(c).strip() for c in rows[hdr_i]]
    col = {name: hdr.index(name) for name in
           ("Area", "SOW", "Cluster", "Partner", "MOCN Date", "Total Sites")
           if name in hdr}

    out = []
    for r in rows[hdr_i + 1:]:
        if len(r) <= col.get("Cluster", 0):
            continue
        cluster = str(r[col["Cluster"]]).strip()
        if not cluster:
            continue
        # Baris agregat seperti 'Indoor' bukan cluster kanonikal — dicatat
        # terpisah supaya tidak dianggap hilang dari siteref.
        canonical = bool(re.match(r"^H_\d{2}\.\d{2}_CL\d+_", cluster))
        rec = {"cluster": cluster, "canonical": canonical}
        for k in ("Area", "SOW", "Partner", "Total Sites"):
            if k in col and len(r) > col[k]:
                rec[k.lower().replace(" ", "_")] = str(r[col[k]]).strip()
        if "MOCN Date" in col and len(r) > col["MOCN Date"]:
            raw = str(r[col["MOCN Date"]]).strip()
            d = parse_tanggal(raw)
            rec["mocn_date_raw"] = raw
            rec["mocn_date"] = d.isoformat() if d else ""
        out.append(rec)
    return out


def cmd_snapshot(a):
    CONFIG.mkdir(parents=True, exist_ok=True)
    print("Mengambil tab SSH SUMMARY ...")
    raw = fetch_sheet_csv(a.sheet_id, a.gid)
    recs = parse_ssh_summary(raw)
    if not recs:
        raise SystemExit("Tidak ada baris cluster terbaca.")

    stamp = datetime.now().strftime("%Y%m%d")
    path = CONFIG / f"cluster_roster_{stamp}.csv"
    fields = ["cluster", "canonical", "area", "sow", "partner",
              "total_sites", "mocn_date", "mocn_date_raw"]
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader(); w.writerows(recs)

    latest = CONFIG / "cluster_roster_latest.csv"
    latest.write_bytes(path.read_bytes())

    canon = sum(1 for r in recs if r["canonical"])
    per_area = {}
    for r in recs:
        per_area[r.get("area", "?")] = per_area.get(r.get("area", "?"), 0) + 1
    print(f"  {len(recs)} baris ({canon} cluster kanonikal)")
    print("  per area: " + ", ".join(f"{k}={v}" for k, v in sorted(per_area.items())))
    belum = [r["cluster"] for r in recs if r["canonical"] and not r.get("mocn_date")]
    if belum:
        print(f"  {len(belum)} cluster BELUM punya tanggal MOCN")
    print(f"\nDitulis: {path.name}  (juga disalin ke cluster_roster_latest.csv)")


# ---------------------------------------------------------------------------
# Rekonsiliasi
# ---------------------------------------------------------------------------

def cmd_check(a):
    roster_path = Path(a.roster) if a.roster else CONFIG / "cluster_roster_latest.csv"
    if not roster_path.is_file():
        raise SystemExit(f"Roster tidak ada: {roster_path}\n"
                         f"Jalankan dulu: py {Path(__file__).name} snapshot")
    if not Path(a.siteref).is_file():
        raise SystemExit(f"Siteref tidak ada: {a.siteref}")

    roster = pd.read_csv(roster_path, dtype=str).fillna("")
    roster = roster[roster["canonical"].str.lower() == "true"]
    if a.area:
        roster = roster[roster["area"].str.lower() == a.area.lower()]
    if roster.empty:
        raise SystemExit("Roster kosong setelah difilter — cek --area.")

    sr = pd.read_csv(a.siteref, dtype=str, low_memory=False).fillna("")
    if "cluster" not in sr.columns:
        raise SystemExit("Kolom 'cluster' tidak ada di siteref.")

    age = (date.today() - date.fromtimestamp(roster_path.stat().st_mtime)).days
    print(f"Roster : {roster_path.name}  ({len(roster)} cluster"
          + (f", area={a.area}" if a.area else "")
          + (f", umur {age} hari)" if age else ", hari ini)"))
    print(f"Siteref: {os.path.basename(a.siteref)}  ({len(sr):,} baris)\n")
    if age >= 7:
        print(f"  ! Snapshot roster sudah {age} hari. Pertimbangkan snapshot ulang.\n")

    r_clusters = set(roster["cluster"])
    s_clusters = {c for c in sr["cluster"] if str(c).strip()}

    baru = sorted(r_clusters - s_clusters)
    asing = sorted(c for c in s_clusters - r_clusters
                   if re.match(r"^H_\d{2}\.\d{2}_CL\d+_", str(c)))
    temu = sorted(r_clusters & s_clusters)

    print("=" * 68)
    print(f"1. DI TRACKER, TIDAK DI SITEREF  ({len(baru)})")
    print("=" * 68)
    if baru:
        print("   Cluster ini ada di tracker tapi tidak akan ter-resolve saat")
        print("   diproses. Yang sudah punya tanggal MOCN paling mendesak.\n")
        sub = roster[roster["cluster"].isin(baru)]
        ber = sub[sub["mocn_date"] != ""].sort_values("mocn_date")
        bel = sub[sub["mocn_date"] == ""]
        for _, r in ber.iterrows():
            print(f"   [MOCN {r['mocn_date']}]  {r['cluster']:<40} "
                  f"{r['total_sites']} site")
        if len(bel):
            print(f"\n   Belum ber-tanggal MOCN ({len(bel)}) — antrean, belum mendesak:")
            for _, r in bel.iterrows():
                print(f"      {r['cluster']:<40} {r['total_sites']} site")
    else:
        print("   (tidak ada)")

    print("\n" + "=" * 68)
    print(f"2. DI SITEREF, TIDAK DI TRACKER  ({len(asing)})")
    print("=" * 68)
    if asing:
        print("   Kemungkinan sudah di-rename di tracker, atau keluar dari scope.\n")
        for c in asing:
            print(f"   {c:<40} {int((sr['cluster'] == c).sum()):>6,} sel")
    else:
        print("   (tidak ada)")

    print("\n" + "=" * 68)
    print("3. SELISIH JUMLAH SITE")
    print("=" * 68)
    key = "tower_id" if "tower_id" in sr.columns else None
    if key is None:
        print("   Dilewati — kolom 'tower_id' tidak ada di siteref.")
    else:
        beda = []
        for _, r in roster[roster["cluster"].isin(temu)].iterrows():
            try:
                target = int(float(r["total_sites"]))
            except (TypeError, ValueError):
                continue
            actual = sr.loc[sr["cluster"] == r["cluster"], key].replace("", pd.NA).nunique()
            if actual != target:
                beda.append((r["cluster"], target, actual))
        if beda:
            print("   tracker vs siteref — selisih bisa berarti siteref belum lengkap,")
            print("   atau ada site yang di-drop dan tracker belum menyesuaikan.\n")
            for c, t, s_ in sorted(beda, key=lambda x: -abs(x[1] - x[2])):
                print(f"   {c:<40} tracker={t:>3}  siteref={s_:>3}  ({s_ - t:+d})")
        else:
            print(f"   Cocok semua untuk {len(temu)} cluster.")

    print("\n" + "=" * 68)
    print("4. SELISIH TANGGAL MOCN")
    print("=" * 68)
    dcol = next((c for c in ("mocn_datetime", "mocn_date") if c in sr.columns), None)
    if dcol is None:
        print("   Dilewati — siteref tidak punya kolom tanggal MOCN.")
    else:
        beda = []
        for _, r in roster[roster["cluster"].isin(temu)].iterrows():
            if not r["mocn_date"]:
                continue
            vals = {str(v)[:10] for v in sr.loc[sr["cluster"] == r["cluster"], dcol]
                    if str(v).strip()}
            if vals and r["mocn_date"] not in vals:
                beda.append((r["cluster"], r["mocn_date"], sorted(vals)[:3]))
        if beda:
            print("   Salah satu dari keduanya basi — biasanya siteref yang belum dibangun ulang.\n")
            for c, t, s_ in beda:
                print(f"   {c:<40} tracker={t}  siteref={', '.join(s_)}")
        else:
            print("   Tidak ada selisih.")

    print("\n" + "=" * 68)
    mendesak = len([c for c in baru
                    if not roster.loc[roster["cluster"] == c, "mocn_date"].eq("").all()])
    if mendesak:
        print(f"RINGKAS: {mendesak} cluster sudah MOCN tapi belum ada di siteref — "
              f"bangun ulang siteref sebelum proses berikutnya.")
    elif baru or asing:
        print("RINGKAS: ada selisih, tapi belum ada yang mendesak.")
    else:
        print("RINGKAS: siteref sejalan dengan tracker.")


# ---------------------------------------------------------------------------

def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("snapshot", help="ambil roster cluster dari tracker")
    s.add_argument("--sheet-id", default=SHEET_ID)
    s.add_argument("--gid", default=GID_SSH_SUMMARY)
    s.set_defaults(fn=cmd_snapshot)

    c = sub.add_parser("check", help="bandingkan siteref dengan roster")
    c.add_argument("--siteref", required=True,
                   help="path safe_siteref_cell_level.csv")
    c.add_argument("--roster", help="default: config/cluster_roster_latest.csv")
    c.add_argument("--area", help="batasi ke satu area, mis. Jabo")
    c.set_defaults(fn=cmd_check)

    a = ap.parse_args(argv)
    a.fn(a)


if __name__ == "__main__":
    main()
