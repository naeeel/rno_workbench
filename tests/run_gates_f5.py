#!/usr/bin/env python3
"""tests/run_gates_f5.py — gerbang F5: arsip KPI harian (PRS + PMOWS) dan tab Request."""
from __future__ import annotations

import csv
import io
import os
import re
import shutil
import sys
import tempfile
import time
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIX = ROOT / "tests" / "fixtures"
WPX = FIX / "workable_prs"
sys.path.insert(0, str(ROOT))
os.environ.setdefault("RNO_WORKBENCH_STATE", tempfile.mkdtemp())
R = []
q = lambda *a: None  # noqa: E731


def gate(gid, desc):
    def deco(fn):
        def run():
            t0 = time.monotonic()
            try:
                st, det = fn()
            except Exception as e:  # noqa: BLE001
                st, det = "FAIL", f"{type(e).__name__}: {e}"
            R.append((gid, desc, st, f"{det} ({time.monotonic() - t0:.1f}s)"))
        return run
    return deco


@gate("G5.1", "template PRS terjadwal: Yesterday + by NE (bukan custom view OSS), system counter, ≤300, struktur = template yang lolos impor")
def g_template():
    import logging
    from core.prs import scheduled as S, xml_builder as B
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    t = Path(tempfile.mkdtemp())
    ps = S.tulis_semua(t)
    cat = B.load_catalog(S.CATALOG)
    bad, info = [], {}
    strip = lambda x: re.sub(r'<objectViewType.*?</checkedObjects>|<date [^>]*/>|<report [^>]*>|dateRangeEnum="\w+"'
                             r'|queryTimeTypeEnum="\w+"', "", x, flags=re.S).split()
    for p in ps:
        x = p.read_text(encoding="utf-8")
        ip = p.stem.rsplit("_IP", 1)[1]
        lama = p.stem.rsplit("_IP", 1)[0] in S.LAMA
        prob = S.periksa(x, hanya_system=not lama) + B.validate_xml(x, B.load_library([p]), cat, ip)
        if re.search(r"_\d{8,14}", re.search(r'<report name="([^"]*)"', x).group(1)):
            prob.append("nama report bercap waktu (jadwal harus bernama tetap)")
        if lama and strip(x) != strip((FIX / S.LAMA[p.stem.rsplit("_IP", 1)[0]]).read_text(encoding="utf-8")):
            prob.append("isi selain objek/tanggal berubah dari template asli")
        bad += [f"{p.name}: {m}" for m in prob]
        info[p.stem] = len(re.findall("<counter ", x))
    d69 = (t / "4G_KPI_Daily_IP69.xml").read_text(encoding="utf-8")
    d197 = (t / "4G_KPI_Daily_IP197.xml").read_text(encoding="utf-8")
    ids = lambda x: re.findall(r'counterId="(\d+)"', x)
    if ids(d69) != ids(d197):
        bad.append("ID counter Daily beda IP69 vs IP197")
    perlu = {tk for r in S.kpi_map() if r["status"] in ("ok", "kira") for e in (r["num_expr"], r["den_expr"])
             for tk in S.TOKEN.findall(e)}
    kurang = perlu - set(re.findall(r'name="(L\.[^"]+)"', d69))
    if kurang:
        bad.append(f"Daily tanpa counter kpi_map: {sorted(kurang)}")
    hc = (t / "4G_KPI_Hourly_Core_IP69.xml").read_text(encoding="utf-8")
    if info["4G_KPI_Hourly_Core_IP69"] != 31 or "L.ChMeas.CQI.DL." in hc or "L.Traffic.User.Avg" not in hc \
            or "L.Cell.Unavail.Dur.Sys" not in hc:
        bad.append("Hourly_Core harus 31 counter, tanpa histogram CQI, dengan L.Traffic.User.Avg (busy hour) dan "
                   "L.Cell.Unavail.Dur.Sys (outage)")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"{len(ps)} XML (IP69+IP197): Daily {info['4G_KPI_Daily_IP69']} · Hourly_Core {info['4G_KPI_Hourly_Core_IP69']} · "
                    f"TA/ASM_RSSI/5G_RSSI diubah ke by NE + Yesterday (isi lain identik); semua counter kpi_map ok/kira "
                    f"tercakup; semua sheet BYLEVEL tanpa objek tetap (custom view OSS ≠ seluruh jaringan)") if not bad else ("FAIL", "; ".join(bad[:5]))


@gate("G5.2", "ingest PRS CSV→Parquet: nilai identik, idempoten, tarikan lebih baru menggantikan, berkas terpotong ditolak")
def g_ingest():
    import duckdb
    from core import arsip_kpi as A, workable_prs as WP
    from core.runtime import KontrakRusak
    root, tmp = Path(tempfile.mkdtemp()), Path(tempfile.mkdtemp())
    fs = sorted(WPX.glob("4G_Workable_Daily_IP*_Query_Result_*.csv"))
    for f in fs:
        A.ingest(f, root, log=q)
    ulang = [r["status"] for f in fs for r in A.ingest(f, root, log=q)]
    bad = [] if ulang == ["lewat", "lewat"] else [f"ingest ulang {ulang}"]
    con = duckdb.connect()
    A.view(con, root)
    a = WP.baca(fs, None, log=q)
    b = con.execute("SELECT * FROM prs").df()
    m = a.merge(b, on=["date", "ne", "local_cell"], suffixes=("_csv", ""))
    beda = sum(int(((m[c + "_csv"] - m[c]).abs() > 0).sum() + (m[c + "_csv"].isna() != m[c].isna()).sum()) for c in WP.WAJIB)
    if len(m) != len(a) or len(b) != len(a) or beda:
        bad.append(f"nilai: {len(m)}/{len(a)} baris cocok, {beda} sel beda")
    # versi pengganti: berkas ber-pembuka & penutup (format 'Save Time'), 3 cell IP197 nilai CQI.15 ×2
    src = next(f for f in fs if "_IP197_" in f.name)
    L = src.read_text(encoding="utf-8").splitlines()
    kol = L[0].split(",")
    j = kol.index("L.ChMeas.CQI.DL.15")
    ubah = []
    for k in (1, 2, 3):
        r = next(csv.reader([L[k]]))
        r[j] = str(float(r[j]) * 2)
        ubah.append((r[1], r[4], float(r[j])))
        s = io.StringIO()
        csv.writer(s, lineterminator="").writerow(r)
        L[k] = s.getvalue()
    baru = tmp / "4G_Workable_Daily_IP197_Query_Result_29991231235959000(4G_Workable).csv"
    baru.write_text("\n\n4G_Workable_Daily_IP197\nSave Time :2099-12-31 23:59:59\nUser Name :uji\n"
                    + "\n".join(L) + f"\nTotal {len(L) - 1} Records\n", encoding="utf-8")
    r = A.ingest(baru, root, log=q)[0]
    if "menggantikan" not in r.get("catatan", ""):
        bad.append("katalog tidak mencatat penggantian")
    A.view(con, root)
    for ne, lc, v in ubah:
        got = con.execute("SELECT \"L.ChMeas.CQI.DL.15\" FROM prs WHERE ne = ? AND local_cell = ?", [ne, lc]).fetchone()[0]
        if got != v:
            bad.append(f"pengganti {ne}/{lc}: {got} ≠ {v}")
    if con.execute("SELECT COUNT(*) FROM prs").fetchone()[0] != len(a):
        bad.append("baris ganda setelah versi pengganti")
    # terpotong: penutup menyebut lebih banyak baris dari yang ada
    pot = tmp / "4G_Workable_Daily_IP69_Query_Result_29991231235959001(4G_Workable).csv"
    L69 = next(f for f in fs if "_IP69_" in f.name).read_text(encoding="utf-8").splitlines()
    pot.write_text("\n\nX\nSave Time :x\nUser Name :x\n" + "\n".join(L69[:500]) + f"\nTotal {len(L69) - 1} Records\n",
                   encoding="utf-8")
    try:
        A.ingest(pot, root, log=q)
        bad.append("berkas terpotong tidak ditolak")
    except KontrakRusak:
        pass
    shutil.rmtree(root, ignore_errors=True)
    shutil.rmtree(tmp, ignore_errors=True)
    return ("PASS", f"{len(a):,} baris × {len(WP.WAJIB)} counter identik CSV = Parquet; ingest ulang → lewat; berkas ber-pembuka/"
                    f"penutup 'Total N Records' terbaca; 3 cell versi lebih baru menggantikan (tercatat di katalog), tanpa baris "
                    f"ganda; berkas terpotong ditolak") if not bad else ("FAIL", "; ".join(bad[:5]))


@gate("G5.3", "query Request = hitung manual dari CSV (level cell/site/cluster, ΣNum/ΣDen) + catatan cakupan + Excel 5 sheet")
def g_request():
    import pandas as pd
    from core import arsip_kpi as A, request as RQ, workable_prs as WP
    root = Path(tempfile.mkdtemp())
    fs = sorted(WPX.glob("4G_Workable_Daily_IP*_Query_Result_*.csv"))
    for f in fs:
        A.ingest(f, root, log=q)
    c = WP.baca(fs, "2026-10-08", log=q)
    sites = ["JAW-JB-CBI-0348", "JAW-BT-TGR-0058", "JAW-JB-KWG-0034"]
    cs = c[c["site"].isin(sites)].copy()
    # siteref sintetis: dua site satu cluster, satu site cluster lain
    peta = pd.DataFrame({"cell": cs["cell"], "tower": cs["site"],
                         "cluster": cs["site"].map({sites[0]: "H_A", sites[1]: "H_A", sites[2]: "H_B"})}).drop_duplicates()
    cqi = lambda x: sum((x[f"L.ChMeas.CQI.DL.{i}"] * i).sum() for i in range(16)) / x[[f"L.ChMeas.CQI.DL.{i}" for i in range(16)]].to_numpy().sum()
    se = lambda x: x["L.Thrp.bits.DL"].sum() / (x["L.ChMeas.PRB.DL.Used.Avg"] * 180e3 * 86400 * x["mode"].map({"TDD": 0.66}).fillna(1)).sum()
    qp = lambda x: x["L.Traffic.DL.SCH.QPSK.TB"].sum() / x[WP.TB].to_numpy().sum() * 100
    bad = []
    for level, kol in (("site", "site"), ("cluster", "cluster"), ("cell", "cell")):
        cs["cluster"] = cs["site"].map(peta.drop_duplicates("tower").set_index("tower")["cluster"])
        man = cs.groupby(kol).apply(lambda x: pd.Series({"CQI": cqi(x), "Spectral Efficiency DL V2": se(x), "QPSK Rate": qp(x)}),
                                    include_groups=False)
        req = RQ.Permintaan(sites=sites + ["JAW-XX-TDK-0000"], kpi=["CQI", "Spectral Efficiency DL V2", "QPSK Rate"],
                            dari="2026-10-07", sampai="2026-10-08", grain="1d", level=level, peminta="gate")
        h = RQ.hitung(req, root, peta, log=q)
        if not all(f"{k} [PRS]" in h["data"] for k in man.columns):
            bad.append(f"{level}: kolom KPI tanpa label sumber [PRS]")
        d = h["data"].rename(columns=lambda x: x.replace(" [PRS]", "")).set_index(
            {"site": "tower", "cluster": "cluster", "cell": "cell"}[level])
        selisih = max(float((d[k] - man[k]).abs().max()) for k in man.columns)
        if len(d) != len(man) or selisih > 1e-9:
            bad.append(f"{level}: {len(d)}/{len(man)} baris, selisih maks {selisih:g}")
        rk = h["ringkasan"].rename(columns=lambda x: x.replace(" [PRS]", "")).set_index(
            {"site": "tower", "cluster": "cluster", "cell": "cell"}[level])
        if float((rk["CQI"] - man["CQI"]).abs().max()) > 1e-9:
            bad.append(f"{level}: ringkasan ≠ data (satu tanggal)")
    cak = " ".join(h["cakupan"]["Keterangan"])
    if "JAW-XX-TDK-0000" not in cak or "2026-10-07" not in " ".join(h["cakupan"]["Butir"]):
        bad.append("cakupan tidak menyebut site tanpa data / tanggal kosong")
    req2 = RQ.Permintaan(sites=sites, kpi=["Total Payload GB", "VoLTE Traffic (Erl)"], dari="2026-10-08", sampai="2026-10-08")
    h2 = RQ.hitung(req2, root, peta, log=q)
    s2 = h2["sumber"].set_index("KPI")
    if "L.Thrp.bits.UL" not in s2.at["Total Payload GB", "Catatan"] or s2.at["VoLTE Traffic (Erl)", "Sumber"] != "PMOWS" \
            or "tarik PMOWS" not in " ".join(h2["cakupan"]["Keterangan"]):
        bad.append("KPI tanpa counter / berstatus 'tidak' tidak dijelaskan apa yang harus ditarik")
    out = RQ.tulis(h, root / "r.xlsx")
    sh = pd.ExcelFile(out).sheet_names
    if sh != ["Data", "Ringkasan", "Num_Den", "Source & formula", "Cakupan"]:
        bad.append(f"sheet {sh}")
    shutil.rmtree(root, ignore_errors=True)
    return ("PASS", "CQI/SE V2/QPSK level site, cluster, cell = hitung manual pandas dari CSV (selisih 0); ringkasan ΣNum/ΣDen; "
                    "site tanpa data & tanggal kosong disebut; counter belum diarsip → 'tarik PRS …'; KPI 'tidak' → "
                    "'tarik PMOWS kolom …'; Excel Data·Ringkasan·Num_Den·Source & formula·Cakupan") if not bad \
        else ("FAIL", "; ".join(bad[:4]))


@gate("G5.8", "kalender cakupan: PASS/partial/kosong per tanggal × sumber, daftar tarik ulang dalam retensi server")
def g_kalender():
    from core import arsip_kpi as A
    root = Path(tempfile.mkdtemp())
    for f in sorted(WPX.glob("4G_Workable_Daily_IP*_Query_Result_*.csv")):
        A.ingest(f, root, log=q)
    h = date.today()
    kunci, kal, tarik = A.cakupan(root, date(2026, 10, 6), date(2026, 10, 8))
    st = kal.get(date(2026, 10, 8), {}).get("PRS 4G 1d", ("kosong", ""))
    bad = []
    if kunci != ["PRS 4G 1d"] or st[0] != "partial" or "Integrity<100% 17" not in st[1]:
        bad.append(f"status 8 Okt {st}")
    dalam = (h - date(2026, 10, 6)).days <= 30
    if dalam and not any("2026-10-06" in t and "kosong" in t for t in tarik):
        bad.append("tanggal kosong dalam retensi PRS tidak masuk daftar tarik ulang")
    if not dalam and any("2026-10-06" in t for t in tarik):
        bad.append("tanggal di luar retensi server ikut daftar tarik ulang")
    shutil.rmtree(root, ignore_errors=True)
    return ("PASS", f"8 Okt = {st[1]}; 6–7 Okt kosong → " + ("masuk daftar tarik ulang (masih di server PRS)" if dalam
                    else "di luar retensi server, tidak ditawarkan")) if not bad else ("FAIL", "; ".join(bad))


@gate("G5.4", "retensi: hourly < hari ini − N dihapus tepat, daily tidak disentuh; berkas mentah > 30 hari dihapus")
def g_retensi():
    from core import arsip_kpi as A
    root, raw = Path(tempfile.mkdtemp()), Path(tempfile.mkdtemp())
    h = date(2026, 10, 10)
    umur = (200, 100, 91, 90, 89, 1)
    for g in ("1h", "1d"):
        for n in umur:
            d = root / "source=PRS" / "tech=4G" / f"grain={g}" / f"date={h - timedelta(days=n)}"
            d.mkdir(parents=True)
            (d / "part-x.parquet").write_bytes(b"x")
    for n in (40, 31, 30, 29):
        (raw / f"{h - timedelta(days=n)}").mkdir()
    A.retensi_hourly(root, 90, h, log=q)
    A.bersihkan_raw(raw, 30, h, log=q)
    sisa = lambda g: sorted((h - date.fromisoformat(p.name[5:])).days
                            for p in (root / "source=PRS" / "tech=4G" / f"grain={g}").glob("date=*"))
    r_sisa = sorted((h - date.fromisoformat(p.name)).days for p in raw.iterdir())
    ok = sisa("1h") == [1, 89, 90] and sisa("1d") == sorted(umur) and r_sisa == [29, 30]
    shutil.rmtree(root, ignore_errors=True)
    shutil.rmtree(raw, ignore_errors=True)
    return ("PASS", "hourly umur 91/100/200 hari dihapus, 1/89/90 tetap; daily semua tetap; raw 31/40 hari dihapus") if ok \
        else ("FAIL", f"1h {sisa('1h')} · 1d {sisa('1d')} · raw {r_sisa}")


@gate("G5.5", "benchmark ukuran & waktu query tercatat (+ proyeksi terhadap sisa disk)")
def g_bench():
    import duckdb
    from core import arsip_kpi as A
    root = Path(tempfile.mkdtemp())
    f = next(WPX.glob("4G_Workable_Daily_IP69_*.csv"))
    r = A.ingest(f, root, log=q)[0]
    con = duckdb.connect()
    cnt = A.view(con, root)
    t0 = time.perf_counter()
    con.execute(f'SELECT site, SUM("{cnt[0]}") FROM prs GROUP BY site').fetchall()
    tq = (time.perf_counter() - t0) * 1000
    b_counter = float(r["mb_parquet"]) * 1e6 / int(r["baris"]) / len(cnt)
    # proyeksi (byte/counter/baris dari data daily nyata; hourly nyata bisa lebih kecil — menunggu sampel IP197)
    c1, j1, n1 = A.LINGKUP[("4G", "1d")]
    c2, j2, n2 = A.LINGKUP[("4G", "1h")]
    daily = c1 * j1 * n1 * b_counter / 1e9                      # 4G Huawei all network × 4G_KPI_Daily
    hourly = c2 * j2 * n2 * b_counter / 1e9                     # IP197 × 24 jam × Hourly_Core (30)
    try:
        bebas = shutil.disk_usage("D:\\").free / 1e9
    except OSError:
        bebas = float("nan")
    out = ROOT / "tests" / "benchmark_f5.csv"
    baru = not out.exists()
    with out.open("a", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        if baru:
            w.writerow(["tanggal", "berkas", "baris", "counter", "mb_parquet", "byte_per_counter", "detik_ingest", "ms_query",
                        "proyeksi_daily_gb_hari", "proyeksi_hourly_gb_hari", "bebas_d_gb"])
        w.writerow([f"{date.today()}", f.name, r["baris"], len(cnt), r["mb_parquet"], f"{b_counter:.2f}", r["detik"], f"{tq:.0f}",
                    f"{daily:.3f}", f"{hourly:.3f}", f"{bebas:.1f}"])
    shutil.rmtree(root, ignore_errors=True)
    return "PASS", (f"{int(r['baris']):,} baris × {len(cnt)} counter = {r['mb_parquet']} MB ({b_counter:.2f} B/counter/baris), "
                    f"ingest {r['detik']} s, query {tq:.0f} ms · proyeksi: daily 4G all network {daily:.3f} GB/hari "
                    f"({daily * 30:.1f} GB/bulan), hourly IP197 {hourly:.2f} GB/hari → tetap {hourly * 30 + hourly / 24 * 60:.0f} GB "
                    f"(30 hari penuh + 60 hari busy hour) · "
                    f"sisa D: {bebas:.1f} GB · tercatat di tests/benchmark_f5.csv")


@gate("G5.7", "kompaksi: daily per bulan & hourly per hari identik, aman bila terputus; hari 31–90 = busy hour per cell; >90 hapus")
def g_kompaksi():
    import duckdb
    from core import arsip_kpi as A
    root = Path(tempfile.mkdtemp())
    for f in sorted(WPX.glob("4G_Workable_Daily_IP*_Query_Result_*.csv")):
        A.ingest(f, root, log=q)
    con = duckdb.connect()
    A.view(con, root)
    sebelum = con.execute("SELECT * EXCLUDE (ne_func) FROM prs ORDER BY ne, local_cell, waktu").df()
    h0 = date(2026, 11, 5)
    A.kompaksi(root, h0, log=q)
    A.view(con, root)
    sesudah = con.execute("SELECT * EXCLUDE (ne_func) FROM prs ORDER BY ne, local_cell, waktu").df()
    bad = []
    if not sebelum.equals(sesudah) or not list(root.glob("source=PRS/tech=4G/grain=1d/month=2026-10/*.parquet")) \
            or list(root.glob("source=PRS/tech=4G/grain=1d/date=*")):
        bad.append("daily: isi berubah / berkas bulanan tidak terbentuk")
    # kompaksi terputus SESUDAH rename: berkas bulanan + sumber lama sama-sama ada → hasil query tetap sama
    mf = next(root.glob("source=PRS/tech=4G/grain=1d/month=2026-10/*.parquet"))
    shutil.copy(mf, mf.with_name("part-c-0.parquet"))
    A.view(con, root)
    if not con.execute("SELECT * EXCLUDE (ne_func) FROM prs ORDER BY ne, local_cell, waktu").df().equals(sebelum):
        bad.append("baris kembar setelah kompaksi terputus tidak disatukan")
    A.kompaksi(root, date(2026, 12, 5), log=q)          # bulan berikut: dua berkas bulanan digabung lagi
    # hourly sintetis: umur 5 (dua berkas → satu), 40 (busy hour), 100 (hapus); sisa .tmp dibuang
    g = root / "source=PRS" / "tech=4G" / "grain=1h"
    for umur in (5, 40, 100):
        d = h0 - timedelta(days=umur)
        out = g / f"date={d}"
        out.mkdir(parents=True)
        for part in (0, 1):
            con.execute(f"""COPY (SELECT * EXCLUDE (waktu, date, integrity) REPLACE ('b{part}' AS batch),
                     TIMESTAMP '{d}' + INTERVAL (h) HOUR AS waktu, 1.0 AS integrity,
                     ("L.ChMeas.RI.Rank2" * (1 + h % 7)) AS "L.Traffic.User.Avg"
                     FROM prs_terbaru, range(24) t(h) WHERE ne LIKE '%KWG%' AND (h % 2 = 0 OR {part} = 0))
                     TO '{(out / f'part-{part}.parquet').as_posix()}' (FORMAT PARQUET)""")
    (g / f"date={h0 - timedelta(days=5)}" / "x.parquet.tmp").write_bytes(b"sisa")
    A.view(con, root, "4G", "1h", "hh")
    n_sel = con.execute(f"SELECT COUNT(DISTINCT (ne, local_cell)) FROM hh WHERE date = DATE '{h0 - timedelta(days=40)}'").fetchone()[0]
    r = A.kompaksi(root, h0, log=q)
    A.view(con, root, "4G", "1h", "hh")
    per = dict((str(a), (b, c)) for a, b, c in con.execute("SELECT date, COUNT(*), COUNT(bh_driver) FROM hh GROUP BY 1").fetchall())
    salah_bh = con.execute(f"""SELECT COUNT(*) FROM hh h WHERE date = DATE '{h0 - timedelta(days=40)}' AND "L.Traffic.User.Avg" <
               (SELECT MAX("L.Traffic.User.Avg") FROM hh x WHERE x.date = h.date AND x.ne = h.ne
                AND x.local_cell = h.local_cell)""").fetchone()[0]
    if r != {"bulan": 0, "hari": 1, "bh": 1, "hapus": 1}:
        bad.append(f"hasil kompaksi hourly {r}")
    if per.get(f"{h0 - timedelta(days=40)}") != (n_sel, n_sel) or salah_bh or f"{h0 - timedelta(days=100)}" in per:
        bad.append(f"busy hour/hapus salah: {per} · bukan-maks {salah_bh}")
    if list(g.rglob("*.tmp")):
        bad.append("sisa .tmp tidak dibuang")
    shutil.rmtree(root, ignore_errors=True)
    return ("PASS", f"daily bulan lalu → 1 berkas, isi identik ({len(sebelum):,} baris); terputus sesudah rename → query tetap "
                    f"sama; hourly umur 5: 2 berkas → 1; umur 40: {n_sel} cell × 1 jam (maks L.Traffic.User.Avg, bh_driver "
                    f"terisi); umur 100 dihapus; sisa .tmp dibuang") if not bad else ("FAIL", "; ".join(bad))


@gate("G5.9", "PMOWS di store bersama: ingest = migrasi arsip lama (identik), tarikan lebih baru menang, Request ambil PMOWS "
              "(tidak/belum, cadangan, 2G) berlabel sumber, selisih PRS vs PMOWS untuk KPI 'ok'")
def g_pmows():
    import contextlib
    import io as _io
    import json
    import os as _os
    import duckdb
    import pandas as pd
    from core import arsip_kpi as A, request as RQ, workable_prs as WP
    from core.archive import ingest as I
    from core.ssh import siteref_tool
    GF = ROOT / "tests" / "golden_f1" / "data"
    t = Path(tempfile.mkdtemp())
    fs = [GF / "input_kwg1082" / "20261002_4G_Hourly.csv", GF / "input_kwg1082" / "20261002_4G_Hourly_SF.csv"]
    bad = []
    for f in fs:
        A.ingest(f, t / "kpi", log=q)
    # 1. migrasi dari arsip lama = ingest langsung
    ref = t / "sr.parquet"
    siteref_tool.convert(GF / "siteref_cache_all_cluster.json", ref)
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    for f in fs:
        with contextlib.redirect_stdout(_io.StringIO()):
            I.ingest_one(f, cat, t / "lama", ref, "gate", False, False)
    dry = A.migrasi_pmows(t / "lama", t / "mig", dry_run=True, log=q)
    if list(t.glob("mig/source=*")):
        bad.append("dry-run menulis berkas")
    A.migrasi_pmows(t / "lama", t / "mig", dry_run=False, log=q)
    con = duckdb.connect()
    for tech in ("4G_XL", "4G_SF"):
        a = A.view(con, t / "kpi", tech, "1h", "a", "PMOWS")
        b = A.view(con, t / "mig", tech, "1h", "b", "PMOWS")
        beda = sum(con.execute(f'SELECT COUNT(*) FROM a JOIN b USING (waktu, ne) WHERE abs(a."{c}" - b."{c}") > '
                               f'1e-6 * greatest(1, abs(b."{c}")) OR (a."{c}" IS NULL) <> (b."{c}" IS NULL)').fetchone()[0]
                   for c in a)
        n = [con.execute(f"SELECT COUNT(*) FROM {v}").fetchone()[0] for v in ("a", "b")]
        if set(a) != set(b) or beda or n[0] != n[1]:
            bad.append(f"{tech}: langsung ≠ migrasi ({n}, {beda} sel)")
    # 2. tarikan PMOWS lebih baru (waktu berkas) menggantikan; berkas lama yang masuk belakangan tidak menimpa
    src = fs[0].read_text(encoding="utf-8").splitlines()
    k = src[0].split(",").index("4G_Connected User Max_KPI")
    baru_l = [src[0]] + [",".join(x if j != k else "9999" for j, x in enumerate(r.split(","))) for r in src[1:]]
    baru = t / "pm_baru.csv"
    baru.write_text("\n".join(baru_l) + "\n", encoding="utf-8")
    _os.utime(baru, (fs[0].stat().st_mtime + 86400,) * 2)
    A.ingest(baru, t / "kpi", log=q)
    A.view(con, t / "kpi", "4G_XL", "1h", "a", "PMOWS")
    if con.execute('SELECT MIN("4G_Connected User Max_KPI") FROM a').fetchone()[0] != 9999:
        bad.append("tarikan PMOWS lebih baru tidak menggantikan")
    # 3. Request: PMOWS untuk 'tidak' + cadangan 'ok' + label sumber; 2G sintetis → sheet sendiri
    c2g = t / "pm_2g.csv"
    c2g.write_text("Time,MOEntity,(2G Cell)Operator,(2G BTS)MSC,2G_TCH Drop_Num,2G_TCH Drop_Den,2G_Avail_KPI(%)\n"
                   "2026-09-27 00:00:00,G1,XL,JAW-JB-KWG-1082,2,100,99.5\n2026-09-27 00:00:00,G2,XL,JAW-JB-KWG-1082,1,300,100\n"
                   "2026-09-27 01:00:00,G1,XL,JAW-JB-KWG-1082,0,50,100\n2026-09-27 01:00:00,G2,XL,JAW-JB-KWG-1082,5,50,98\n",
                   encoding="utf-8")
    A.ingest(c2g, t / "kpi", log=q, tech_pmows="2G")
    js = json.loads((GF / "siteref_cache_all_cluster.json").read_text(encoding="utf-8"))
    peta = pd.DataFrame([(x, v.get("tower"), js["mo_to_cluster"].get(x)) for x, v in js["lookup"].items()],
                        columns=["cell", "tower", "cluster"])
    req = RQ.Permintaan(sites=["JAW-JB-KWG-1082"], kpi=["CQI", "VoLTE Traffic (Erl)"], dari="2026-09-27",
                        sampai="2026-09-27", grain="1h", level="site")
    h = RQ.hitung(req, t / "kpi", peta, log=q)
    s = h["sumber"].set_index("KPI")
    if not {"CQI [PMOWS]", "VoLTE Traffic (Erl) [PMOWS]"} <= set(h["data"].columns) \
            or "cadangan" not in s.at["CQI", "Catatan"] or len(h["data"]) != 24:
        bad.append(f"Request PMOWS: kolom {list(h['data'].columns)[:6]}")
    raw = pd.read_csv(fs[0])
    raw = raw[raw["Time"].str.startswith("2026-09-27")]
    cqi = raw.groupby("Time")["4G_Cell_CQI_Num"].sum() / raw.groupby("Time")["4G_Cell_CQI_Den"].sum()
    if float((h["data"]["CQI [PMOWS]"].to_numpy() - cqi.to_numpy()).__abs__().max()) > 1e-9:
        bad.append("CQI PMOWS ≠ ΣNum/ΣDen dari CSV")
    g2 = h["data2g"]
    if not len(g2) or abs(float(g2["2G_TCH Drop (ΣNum/ΣDen)"].iloc[0]) - 3 / 400) > 1e-12:
        bad.append(f"2G: {g2.to_dict('records')[:1]}")
    # 4. KPI 'ok' di dua sumber: PRS dipakai + selisih ke PMOWS di Source
    fx = sorted(WPX.glob("4G_Workable_Daily_IP*_Query_Result_*.csv"))
    for f in fx:
        A.ingest(f, t / "kpi", log=q)
    c = WP.baca(fx, "2026-10-08", log=q)
    c = c[c["site"].isin(["JAW-JB-CBI-0348", "JAW-BT-TGR-0058"])]
    pm = pd.DataFrame({"Time": "2026-10-08 00:00:00", "MOEntity": c["cell"], "(4G eNodeB FDD)MSC": c["site"],
                       "(4G Cell FDD)BAND": c["band"],
                       "4G_Cell_CQI_Num": sum(c[f"L.ChMeas.CQI.DL.{i}"] * i for i in range(16)) * 1.02,
                       "4G_Cell_CQI_Den": c[[f"L.ChMeas.CQI.DL.{i}" for i in range(16)]].sum(axis=1)})
    pm.to_csv(t / "pm_day.csv", index=False)
    A.ingest(t / "pm_day.csv", t / "kpi", log=q, tech_pmows="4G_XL")
    pk = pd.DataFrame({"cell": c["cell"], "tower": c["site"], "cluster": None})
    h3 = RQ.hitung(RQ.Permintaan(sites=["JAW-JB-CBI-0348", "JAW-BT-TGR-0058"], kpi=["CQI"], dari="2026-10-08",
                                 sampai="2026-10-08", grain="1d"), t / "kpi", pk, log=q)
    s3 = h3["sumber"].set_index("KPI")
    sel = s3.at["CQI", "Selisih PRS vs PMOWS %"] if "Selisih PRS vs PMOWS %" in s3 else None
    if s3.at["CQI", "Sumber"] != "PRS" or "CQI [PRS]" not in h3["data"] or sel is None or abs(sel - (1 / 1.02 - 1) * 100) > 1e-6:
        bad.append(f"pembanding PRS vs PMOWS: sumber {s3.at['CQI', 'Sumber']}, selisih {sel}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"PMOWS XL/SF: ingest langsung = migrasi arsip lama (dry-run {sum(r['baris_lebar'] for r in dry):,} baris, "
                    f"tidak menulis); tarikan lebih baru menang; Request: CQI cadangan PMOWS = ΣNum/ΣDen CSV, VoLTE Erl "
                    f"[PMOWS], 2G → sheet sendiri; KPI 'ok' di dua sumber → PRS + selisih {sel:.2f}% ke PMOWS") if not bad \
        else ("FAIL", "; ".join(bad[:4]))


@gate("G5.6", "kesetaraan PMOWS vs PRS per KPI (mengubah 'kira' → 'ok'/'tidak' di kpi_map)")
def g_setara():
    return "PENDING", "menunggu tarikan 1 hari, 3–5 site, kedua sumber (PMOWS Day + PRS 4G_KPI_Daily)"


def main():
    for g in (g_template, g_ingest, g_request, g_retensi, g_bench, g_kompaksi, g_kalender, g_pmows, g_setara):
        g()
    w = max(len(d) for _, d, _, _ in R)
    md = io.StringIO()
    for gid, d, st, det in R:
        print(f"{gid}  {st:8} {d:<{w}}  {det}")
        md.write(f"| {gid} | {d} | **{st}** | {det} |\n")
    if "--md" in sys.argv:
        (ROOT / "tests" / "GATE_F5.md").write_text(
            "# Gerbang F5\n\n| ID | Gerbang | Status | Detail |\n|---|---|---|---|\n" + md.getvalue(), encoding="utf-8")
    return 1 if any(st == "FAIL" for _, _, st, _ in R) else 0


if __name__ == "__main__":
    sys.exit(main())
