#!/usr/bin/env python3
"""tests/run_gates_f7.py — gerbang F7: aturan Workable per band satuan (PIC 13 Okt), Avail stable, proyeksi 5G,
keluaran per cluster, migrasi pembaca arsip lama."""
from __future__ import annotations

import contextlib
import io
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FX = ROOT / "tests" / "fixtures"
F6 = FX / "f6"
GF = ROOT / "tests" / "golden_f1" / "data"
sys.path.insert(0, str(ROOT))
os.environ.setdefault("RNO_WORKBENCH_STATE", tempfile.mkdtemp())
R = []
q = lambda *a: None  # noqa: E731
DETAIL: dict[str, object] = {}           # angka untuk laporan (dicetak di akhir)


def gate(gid, desc):
    def deco(fn):
        def run():
            t0 = time.monotonic()
            try:
                st, det = fn()
            except Exception as e:  # noqa: BLE001
                import traceback
                st, det = "FAIL", f"{type(e).__name__}: {e} @ {traceback.extract_tb(e.__traceback__)[-1].lineno}"
            R.append((gid, desc, st, f"{det} ({time.monotonic() - t0:.1f}s)"))
        return run
    return deco


def _prs_csv(path, report, kepala, rows):
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(f"{report}\nSave Time :2026-10-12 20:00:00\nUser Name :gate\n\n" + ",".join(kepala) + "\n")
        for r in rows:
            f.write(",".join(str(x) for x in r) + "\n")


MODE = {"lama (kelompok, spesifikasi 8 Okt)": dict(per_band=False, profil="spesifikasi 8 Okt", avail=False),
        "per band, reviewer": dict(per_band=True, profil="reviewer", avail=False),
        "per band, spesifikasi 8 Okt": dict(per_band=True, profil="spesifikasi 8 Okt", avail=False),
        "per band, reviewer + Avail (data belum ada)": dict(per_band=True, profil="reviewer", avail=True)}


@gate("G7.2", "Workable per band satuan (PIC 13 Okt): profil reviewer/spesifikasi 8 Okt, kolom per band, pembanding, Avail stable")
def g_band():
    import pandas as pd
    from core import arsip_kpi as A, ssh_tracker as ST, workable_daily as WD, workable_prs as WP
    from core.archive import ingest as I
    from core.ssh import siteref_tool
    bad = []
    # a) tabel ambang
    am = {(p, k, b): (op, float(v), per, src) for p in ("reviewer", "spesifikasi 8 Okt")
          for (k, b), a in WD.load_ambang(profil=p, kelompok=False, avail=True).items()
          for op, v, per, src in [(a.op, a.nilai, a.peran, "")]}
    harap = {("reviewer", "SE", "L850"): 1.1, ("reviewer", "SE", "L900"): 1.1, ("reviewer", "SE", "L1800"): 1.5,
             ("reviewer", "SE", "L2100"): 1.5, ("reviewer", "SE", "L2300"): 1.9, ("reviewer", "Rank2", "L2300"): 20,
             ("reviewer", "CQI", "L2100"): 7, ("reviewer", "QPSK", "L1800"): 50,
             ("spesifikasi 8 Okt", "SE", "L900"): 1.0, ("spesifikasi 8 Okt", "SE", "L2300"): 1.7,
             ("spesifikasi 8 Okt", "Rank2", "L850"): 20, ("spesifikasi 8 Okt", "Rank2", "L2100"): 35,
             ("spesifikasi 8 Okt", "Rank2", "L2300"): 35}
    salah = {k: am.get(k) for k, v in harap.items() if am.get(k, (0, -1))[1] != v}
    rows = WD.baris_ambang(profil="reviewer")
    av = [r for r in rows if r["kpi"] == "Avail"]
    if salah or WD.profil_tersedia() != ["reviewer", "spesifikasi 8 Okt"] or am[("reviewer", "QPSK", "L1800")][2] != "blokir" \
            or not av or av[0]["peran"] != "blokir" or av[0]["sumber"] != "PIC 13 Okt" or float(av[0]["ambang"]) != 99 \
            or not all("ASUMSI" in r["catatan"] for r in rows if r["kpi"] == "Rank2"):
        bad.append(f"ambang: {salah or 'profil/Avail/asumsi Rank2'}")
    k = WD.load_ambang(profil="spesifikasi 8 Okt", kelompok=True, avail=False)
    if (k[("SE", "LB")].nilai, k[("SE", "MB")].nilai, k[("SE", "HB")].nilai, k[("Rank2", "HB")].nilai) != (1.0, 1.5, 1.7, 35):
        bad.append("mode lama (kelompok) dari baris band satuan")
    # b) PRS 8 Okt: site yang di-reject reviewer
    df = WP.baca(sorted((FX / "workable_prs").glob("4G_Workable_Daily_IP*_Query_Result_*.csv")), "2026-10-08", log=q)
    hasil = {}
    for nm, kw in list(MODE.items())[:3]:
        with WD.aturan(**kw):
            h, pb, _ = WD.run(Path("kosong"), "2026-10-08", per_band=WP.per_band(df, log=q), log=q)
            hasil[nm] = (h.set_index("Site"), pb)
    lama, rev, spek = (hasil[n][0] for n in list(MODE)[:3])
    l2100 = ["JAW-JB-KWG-1015", "JAW-JB-KWG-1017", "JAW-JB-KWG-1114"]
    for s in l2100:
        if rev.at[s, "Status"] == "Workable" or "SE L2100" not in rev.at[s, "Yang kurang"]:
            bad.append(f"{s}: per band tidak gagal di L2100 ({rev.at[s, 'Status']}, {rev.at[s, 'Yang kurang'][:60]})")
    if lama.at["JAW-JB-KWG-1015", "Status"] != "Workable":
        bad.append("KWG-1015 versi lama harus PASS (MB gabungan 1,64 menutupi L2100 1,31)")
    cbi = rev.loc["JAW-JB-CBI-8363"]
    if cbi["Status"] == "Workable" or not (1.5 < cbi["SE L2100"] < 1.51):
        bad.append(f"CBI-8363: {cbi['Status']} SE L2100 {cbi['SE L2100']}")
    kol = list(rev.columns)
    if not {"SE L850", "SE L1800", "SE L2100", "SE L2300", "Rank2 L2100", "Status (spesifikasi 8 Okt)"} <= set(kol) \
            or any(c.endswith((" LB", " MB", " HB")) for c in kol) or set(hasil[list(MODE)[1]][1]["band"]) - set(WD.BAND_SATUAN.values()):
        bad.append(f"kolom per band satuan: {[c for c in kol if c.startswith('SE ')]}")
    # c) pembanding: kolom + teks jumlah berubah
    n_beda = int((rev["Status (spesifikasi 8 Okt)"] != rev["Status"]).sum())
    if "Status (reviewer)" not in spek.columns or n_beda == 0:
        bad.append("pembanding profil")
    # d) Avail stable: sintetis (PRS 4G_KPI_Daily L.Cell.Unavail.Dur.Sys) + PMOWS NAV dari tarikan golden (store = arsip lama)
    t = Path(tempfile.mkdtemp())
    ok_l21 = [s for s in rev.index if rev.at[s, "Status"] == "Workable" and pd.notna(rev.at[s, "SE L2100"])]
    sb, sc, sd = ok_l21[:3]          # sb: 97,2% H-2 (data lengkap) · sc: hanya H-1 ≥99% · sd: hanya H-1 = 98%
    cells = df[df["site"].isin(["JAW-JB-KWG-1015", sb, sc, sd])][["ne", "site", "cell", "local_cell", "mode", "band"]]         .drop_duplicates("cell")
    rows = []
    for d in ("2026-10-06", "2026-10-07", "2026-10-08"):
        for _, c in cells.iterrows():
            if c["site"] in (sc, sd) and d != "2026-10-08":
                continue                                 # data availability sebagian (1/3 hari)
            un = 0
            if c["site"] == sb and c["band"] == "2100" and d == "2026-10-07":
                un = round(86400 * 0.028)                # 97,2 % pada H-2
            if c["site"] == sd and c["band"] == "1800":
                un = round(86400 * 0.02)                 # 98 % pada H-1 (data belum lengkap tetap HOLD)
            rows.append([d, c["ne"], "CELL_" + c["mode"], c["cell"], c["local_cell"], "F", "100%", un])
    # jalur F7-3: kolom L.Cell.Unavail.Dur.Sys(s) di CSV 4G_Workable_Daily (dibaca read_prs_csv → avail_long)
    kep = ["Date", "eNodeB Name", "Cell FDD TDD Indication", "Cell Name", "LocalCell Id", "eNodeB Function Name",
           "Integrity", "L.Cell.Unavail.Dur.Sys(s)"]
    _prs_csv(t / "4G_KPI_Daily_IP69_Query_Result_20261009060000000(4G_KPI_Daily).csv", "4G_KPI_Daily_IP69", kep, rows)
    A.ingest_csv(next(t.glob("4G_KPI_Daily*.csv")), t / "kpi", log=q)
    avd = WD.avail_hari("2026-10-08", 3, kpi_root=t / "kpi")
    src = pd.read_csv(next(t.glob("4G_KPI_Daily*.csv")), skiprows=4, dtype=str)
    src.columns = [c.replace("(s)", "") for c in src.columns]
    dfa = src.rename(columns={"Date": "date", "eNodeB Name": "ne", "Cell Name": "cell", "LocalCell Id": "local_cell"})
    dfa["site"] = dfa["ne"].str.extract(WP._TAG)[0]
    dfa["band"] = dfa["cell"].str.extract(WP._KODE)[0].map(WP.BAND_KODE)
    dfa["jam"] = 0
    dfa[WP.UNAVAIL] = pd.to_numeric(dfa[WP.UNAVAIL])
    avw = WP.avail_long(dfa)
    mm = avw.merge(avd, on=["site", "band", "date"], suffixes=("_w", "_a"))
    if len(mm) != len(avd) or (mm.up_s_w != mm.up_s_a).any() or (mm.periode_s_w != mm.periode_s_a).any():
        bad.append(f"avail CSV Workable ≠ arsip: {len(avw)}/{len(avd)}/{len(mm)}")
    with WD.aturan(per_band=True, profil="reviewer", avail=True, hari=3):
        h, pb, _ = WD.run(Path("kosong"), "2026-10-08", per_band=WP.per_band(df, log=q), log=q, avail=avd)
        h = h.set_index("Site")
        hk, _, _ = WD.run(Path("kosong"), "2026-10-08", per_band=WP.per_band(df, log=q), log=q, avail=None)
        hk = hk.set_index("Site")
    k92 = h.loc[sb]
    if k92["Status"] != "Tidak stabil" or not str(k92["Avail"]).startswith("N")             or "Avail L2100 97.2% H-2 (thr >=99%)" not in k92["Yang kurang"] or abs(k92["Avail L2100 H-2"] - 97.2) > 0.01:
        bad.append(f"{sb} avail: {k92['Status']} {k92['Avail']} {str(k92['Yang kurang'])[-60:]}")
    if h.at["JAW-JB-KWG-1015", "Avail"] != "Y (3/3 hari)" or h.at["JAW-JB-CBI-8363", "Avail"] != "belum dinilai (0/3 hari)":
        bad.append(f"avail Y/belum: {h.at['JAW-JB-KWG-1015', 'Avail']} {h.at['JAW-JB-CBI-8363', 'Avail']}")
    if h.at[sc, "Status"] != "Workable" or h.at[sc, "Avail"] != "belum dinilai (1/3 hari)":
        bad.append(f"{sc} data sebagian ≥99%: {h.at[sc, 'Status']} {h.at[sc, 'Avail']} (status tidak boleh turun)")
    if h.at[sd, "Status"] != "Tidak stabil":
        bad.append(f"{sd} data sebagian dengan hari 98%: {h.at[sd, 'Status']} (harus HOLD (Avail))")
    # tanpa data availability: status = penilaian KPI saja (tidak diturunkan), NO DATA hanya bila KPI kosong
    if not (hk["Status"] == rev["Status"].reindex(hk.index)).all() or not hk["Avail"].eq("belum dinilai (0/3 hari)").all():
        bad.append("tanpa data availability: status harus sama dengan penilaian KPI, Avail 'belum dinilai (0/3 hari)'")
    for s in ("JAW-JB-KWG-1408", "JAW-JB-KWG-1114"):         # reject karena availability/NAV — arsip laptop belum punya
        if not hk.at[s, "Avail"].startswith("belum dinilai"):
            bad.append(f"{s}: avail {hk.at[s, 'Avail']}")
    # PMOWS NAV: store bersama = arsip lama (paritas), varian Exclude Project
    ref = t / "sr.parquet"
    siteref_tool.convert(GF / "siteref_cache_all_cluster.json", ref)
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    for f in ("20261002_4G_Hourly.csv", "20261002_4G_Hourly_SF.csv"):
        with contextlib.redirect_stdout(io.StringIO()):
            I.ingest_one(GF / "input_kwg1082" / f, cat, t / "lama", ref, "f7", False, False)
        A.ingest(GF / "input_kwg1082" / f, t / "kpi2", log=q)
    peta = pd.read_parquet(ref).rename(columns={"entity": "cell", "site_id": "tower"})[["cell", "tower", "cluster"]]
    a1 = WD.avail_hari("2026-09-29", 3, kpi_root=t / "kpi2", peta=peta, utama="PMOWS")
    a2 = WD.avail_hari("2026-09-29", 3, archive=t / "lama", utama="PMOWS")
    m = a1.merge(a2, on=["site", "band", "date"], suffixes=("_s", "_l"))
    pct = lambda x, y: x / y * 100  # noqa: E731
    sel = (pct(m.up_s_s, m.periode_s_s) - pct(m.up_s_l, m.periode_s_l)).abs().max() if len(m) else 99
    if not len(a1) or len(m) != len(a1) or sel > 1e-6:
        bad.append(f"PMOWS NAV store vs arsip lama: {len(a1)}/{len(a2)}/{len(m)} baris, selisih {sel}")
    shutil.rmtree(t, ignore_errors=True)
    # e) sebaran 11/12 Okt: versi lama vs per band reviewer vs per band spesifikasi (+ Avail, arsip kosong)
    dist = {}
    for tgl, trk in (("2026-10-11", "remaining_SSH_12oct_update2.xlsx"), ("2026-10-12", "remaining_SSH_13oct_update2.xlsx")):
        d = WP.baca(sorted(F6.glob("4G_Workable_Daily_IP*.csv")), tgl, log=q)
        ssh, _ = ST.read(F6 / trk)
        for nm, kw in MODE.items():
            with WD.aturan(**kw):
                hh, _, _ = WD.run_remaining(Path(tempfile.mkdtemp()) / "k", ssh, tgl, None, log=q,
                                            per_band=WP.per_band(d, log=q))
            e = WD.engineering(hh)
            dist[(tgl, nm)] = (e["KPI Status"].value_counts().to_dict(), e["Priority Class"].value_counts().to_dict())
    DETAIL["sebaran"] = dist
    DETAIL["prs8"] = {nm: hasil[nm][0]["Status"].map(WD.LABEL_KPI).value_counts().to_dict() for nm in list(MODE)[:3]}
    ringkas = "; ".join(f"{tgl[5:]} {nm.split(',')[0] if nm.startswith('lama') else nm}: "
                        f"PASS {v[0].get('PASS', 0)}/FAIL {v[0].get('FAIL', 0)}/NO DATA {v[0].get('NO DATA', 0)}"
                        for (tgl, nm), v in dist.items() if "Avail" not in nm)
    return ("PASS", f"ambang 2 profil + Avail (PIC 13 Okt, blokir); KWG-1015/1017/1114 gagal SE L2100 (KWG-1015 versi lama "
                    f"PASS); CBI-8363 tidak PASS (L850 + QPSK; SE L2100 1,504 lolos — koreksi); kolom per band satuan; "
                    f"pembanding {n_beda} site beda; Avail: {sb} L2100 97,2% H-2 → HOLD (Avail), data 1/3 hari ≥99% → status "
                    f"tetap + 'belum dinilai (1/3 hari)', 1/3 hari 98% → HOLD, tanpa data → status KPI (KWG-1408/1114 "
                    f"belum dinilai); CSV Workable (L.Cell.Unavail.Dur.Sys) = arsip; NAV PMOWS store = arsip lama; {ringkas}") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G7.3", "Template 4G_Workable_Daily IP69/IP197: + L.Cell.Unavail.Dur.Sys, tetap 1 sheet DAY, nama report tetap; XML preset memuatnya")
def g_template():
    import re
    import xml.etree.ElementTree as ET
    from core.prs import presets as P, xml_builder as B
    bad = []
    for ip in ("69", "197"):
        f = ROOT / "data" / "prs_templates" / f"4G_Workable_Daily_IP{ip}.xml"
        r = ET.parse(f).getroot()
        sh = r.findall(".//sheet")
        cnt = {c.get("name"): c.get("counterId") for c in r.findall(".//counter")}
        if len(sh) != 1 or sh[0].find(".//timeCondition").get("timeDimType") != "DAY" or len(cnt) != 29                 or cnt.get("L.Cell.Unavail.Dur.Sys") != "1526727209" or r.find("report").get("name") != f"4G_Workable_Daily_IP{ip}":
            bad.append(f"IP{ip}: {len(sh)} sheet, {len(cnt)} counter, unavail {cnt.get('L.Cell.Unavail.Dur.Sys')}")
    t = Path(tempfile.mkdtemp())
    ex = [B.load_export(p) for p in sorted(FX.glob("*_Cell_WholeNet*.csv"))]
    import logging
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    w, _ = P.run(P.DEFAULT, sorted({s for e in ex for s in e.index})[:5], ex, t, "2026-10-13 00:00", "2026-10-13 23:59")
    if not w or not all('name="L.Cell.Unavail.Dur.Sys"' in x.read_text(encoding="utf-8") for x in w):
        bad.append("XML preset Workable tanpa counter availability")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"IP69 & IP197: 29 system counter (+L.Cell.Unavail.Dur.Sys id 1526727209), 1 sheet DAY, nama report "
                    f"tetap; {len(w)} XML preset memuat counter itu — IMPOR ULANG ke PRS") if not bad else ("FAIL", "; ".join(bad))


@gate("G7.5", "Peringatan disk: WARNING bila sisa < kebutuhan 60 hari (proyeksi) atau < 10 GB; 'cukup untuk ±N hari'")
def g_disk():
    from core import arsip_kpi as A
    bad = []
    asli = A.disk
    t = Path(tempfile.mkdtemp())
    try:
        pj = {("4G", "1d"): dict(gb_hari=1.0, gb_bulan=30.0),                  # daily: 1 GB/hari terus
              ("4G", "1h"): dict(gb_hari=2.0, gb_tetap=20.0),                   # hourly: 2 GB/hari sampai 20 GB lalu tetap
              ("5G", "1d"): dict(gb_hari=9.0, gb_bulan=270.0, perkiraan=True)}  # belum diarsip → tidak dihitung
        kasus = [((300, 250, 50.0), True, 30), ((300, 200, 100.0), False, 80), ((300, 295, 5.0), True, 1),
                 ((300, 10, 290.0), False, 270)]
        for (tot, pakai, bebas), warn, hari in kasus:
            A.disk = lambda root, _v=(tot, pakai, bebas): _v
            k = A.ketahanan_disk(t, pj=pj)
            # kebutuhan 60 hari = 60×1 + min(120, 20) = 80 GB; cukup: 1·d + min(2d, 20) = bebas
            if abs(k["kebutuhan"] - 80) > 1e-9 or k["cukup_hari"] != hari:
                bad.append(f"bebas {bebas}: kebutuhan {k['kebutuhan']}, cukup {k['cukup_hari']} (harap {hari})")
            ada = (bebas < A.DISK_MIN_GB or bebas < k["kebutuhan"])
            if ada != warn:
                bad.append(f"bebas {bebas}: warning {ada} (harap {warn})")
        A.disk = lambda root: (300, 100, 200.0)
        k = A.ketahanan_disk(t, pj={("4G", "1h"): dict(gb_hari=2.0, gb_tetap=20.0)})
        if k["cukup_hari"] is not None:
            bad.append("hanya hourly (retensi) → tidak pernah habis")
    finally:
        A.disk = asli
        shutil.rmtree(t, ignore_errors=True)
    return ("PASS", "kebutuhan 60 hari = daily × 60 + hourly s/d keadaan tetap; sisa 50 GB < 80 → WARNING (cukup ±30 hari), "
                    "100 GB → aman (±80 hari), 5 GB → WARNING (<10 GB); proyeksi 'perkiraan' (belum diarsip) tidak dihitung; "
                    "hanya hourly ber-retensi → tidak habis") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G7.6", "Proyeksi 5G otomatis dari whole-network NR (bukan dugaan 40.000), objek ASM harian dari tarikan yang diarsip")
def g_lingkup():
    from core import arsip_kpi as A
    from core.prs import xml_builder as B
    bad = []
    t = Path(tempfile.mkdtemp())
    wn = t / "wn"
    wn.mkdir()
    nr = sorted(FX.glob("NR_Cell_WholeNet*.csv"))
    for f in nr + sorted(FX.glob("LTE_Cell_WholeNet*.csv")):
        shutil.copy(f, wn / f.name)
    harap = sum(len(B.load_export(f).rows) for f in nr)
    h = A.hitung_nr(wn)
    lk0, dug0, _ = A.lingkup(t / "kpi", None)
    lk, dug, ket = A.lingkup(t / "kpi", wn)
    if not h or h["cell"] != harap or lk[("5G", "1h")][0] != harap or ("5G", "1h") in dug or ("5G", "1d") not in dug0             or lk0[("5G", "1d")][0] != 40_000 or not A.nr_siap(wn):
        bad.append(f"NR: {h} lingkup {lk.get(('5G', '1h'))}")
    with contextlib.redirect_stdout(io.StringIO()):
        for f in sorted((FX / "f7").glob("*(ASM).csv")) + [FX / "f7" / "RSSI_20261014_081953_5G.csv"]:
            A.ingest_csv(f, t / "kpi", log=q)
    lk, dug, ket = A.lingkup(t / "kpi", wn)
    pj = A.proyeksi(t / "kpi", 30, 90, wn)
    if lk[("4G_SEQ", "1d")][0] != 34 or ("4G_SEQ", "1d") in dug or pj[("5G", "1h")]["dugaan"]             or pj[("5G", "1h")]["lingkup"] != harap or "whole-network NR" not in pj[("5G", "1h")]["sumber"]:
        bad.append(f"ASM/proyeksi: {lk[('4G_SEQ', '1d')]} {pj.get(('5G', '1h'))}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"5G {harap:,} cell dari whole-network NR fixture (tanpa NR → cadangan 40.000 'dugaan'); objek ASM = tarikan "
                    f"diarsip (34); proyeksi 5G RSSI per jam/TA harian memakai lingkup itu") if not bad else ("FAIL", "; ".join(bad))


@gate("G7.7", "Keluaran per cluster: DEFAULT satu workbook (kolom Cluster), opsi pecah per cluster; TQL/XML default satu berkas")
def g_keluaran():
    import pandas as pd
    from openpyxl import load_workbook
    from core import arsip_kpi as A, hygiene_mentah as HM, submission_plan as SP
    bad = []
    t = Path(tempfile.mkdtemp())
    with contextlib.redirect_stdout(io.StringIO()):
        for f in sorted((FX / "f7").glob("*.csv")):
            A.ingest_csv(f, t / "kpi", log=q)
    plan, _ = SP.baca(F6 / "Submission_Plan_13-Oct_ZMG_Compile.xlsx")
    sc = SP.site_cluster(plan)
    satu, tanpa = HM.ekspor(t / "kpi", "2026-10-13", "2026-10-13", sc, t / "a", log=q)
    pecah, _ = HM.ekspor(t / "kpi", "2026-10-13", "2026-10-13", sc, t / "b", log=q, pecah=True)
    wb = load_workbook(satu[0], read_only=True)
    r = list(wb["4G_RSSI_BH"].values)
    d = pd.DataFrame(r[1:], columns=r[0])
    st = list(wb["Site tanpa data"].values)
    wb.close()
    n_cl = len(set(sc.values()))
    if len(satu) != 1 or satu[0].name != "Hygiene_Mentah_2026-10-13.xlsx" or len(pecah) != n_cl             or list(d.columns[:2]) != ["Tower ID", "Cluster"] or d["Cluster"].nunique() < 2             or len(st) - 1 != int((tanpa["Tanpa data"] > 0).sum()):
        bad.append(f"satu workbook: {len(satu)} berkas, per cluster {len(pecah)}/{n_cl}, cluster di sheet {d['Cluster'].nunique()}")
    src = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if 'self.s.get("keluaran_per_cluster", "0") == "1"' not in src:
        bad.append("checkbox pecah per cluster default OFF tidak ditemukan")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"default 1 workbook (kolom Cluster, {d['Cluster'].nunique()} cluster di sheet 4G_RSSI_BH, site tanpa data "
                    f"tercatat); opsi pecah → {len(pecah)} berkas untuk {n_cl} cluster; TQL/XML: checkbox 'pecah per cluster' "
                    f"default OFF (satu berkas), setting keluaran_per_cluster dipakai bersama tab Tarik & Workable")         if not bad else ("FAIL", "; ".join(bad))


def _arsip_ganda(t, buang=0, potong=False):
    """Tarikan golden 4G XL+SF hourly → arsip lama (siteref) & store bersama; `buang` cell KWG-1082 dihapus dari siteref;
    potong=True: jam ≥ 12 tanggal 29 Sep dibuang (hari hourly tidak lengkap)."""
    import pandas as pd
    from core import arsip_kpi as A
    from core.archive import ingest as I
    from core.ssh import siteref_tool
    ref = t / "sr.parquet"
    siteref_tool.convert(GF / "siteref_cache_all_cluster.json", ref)
    sr = pd.read_parquet(ref)
    hilang = []
    if buang:
        sel = sr[sr["site_id"] == "JAW-JB-KWG-1082"]["entity"].head(buang)
        hilang = list(sel)
        sr = sr[~sr["entity"].isin(hilang)]
        sr.to_parquet(ref, index=False)
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    for f in ("20261002_4G_Hourly.csv", "20261002_4G_Hourly_SF.csv"):
        src = GF / "input_kwg1082" / f
        if potong:
            import re as _re
            baris = src.read_text(encoding="utf-8-sig").splitlines()
            baris = [x for x in baris if not _re.match(r'"?2026-09-29 (1[2-9]|2[0-3]):', x)]
            src = t / f
            src.write_text(chr(10).join(baris) + chr(10), encoding="utf-8")
        with contextlib.redirect_stdout(io.StringIO()):
            I.ingest_one(src, cat, t / "lama", ref, "f7", False, False)
        A.ingest(src, t / "kpi", log=q)
    peta = sr.rename(columns={"entity": "cell", "site_id": "tower"})[["cell", "tower", "cluster"]]
    return peta, hilang


@gate("G7.9", "migrasi 3/…: diagnosa Workable (cell tanpa site, hari hourly tidak lengkap) dari store = arsip lama")
def g_diagnosa():
    import re
    from core import workable_daily as WD
    bad = []
    t = Path(tempfile.mkdtemp())
    peta, hilang = _arsip_ganda(t, buang=5, potong=True)
    inti = lambda xs: sorted(re.sub(r"\(contoh site:.*\)|tidak ikut dinilai.*$", "", x).strip() for x in xs)  # noqa: E731
    n = 0
    for tgl in ("2026-09-27", "2026-09-28", "2026-09-29", "2026-09-30"):
        a, b = WD.diagnosa(t / "lama", tgl), WD.diagnosa_store(t / "kpi", tgl, peta)
        n += len(a)
        if inti(a) != inti(b):
            bad.append(f"{tgl}: lama {inti(a)} ≠ store {inti(b)}")
    if not any("tidak lengkap 24 jam" in x for x in WD.diagnosa(t / "lama", "2026-09-29")):
        bad.append("hari tidak lengkap (29 Sep jam ≥ 12 dibuang) tidak terdeteksi — uji tidak bermakna")
    if not WD.tanggal_tersedia_store(t / "kpi"):
        bad.append("tanggal_tersedia_store kosong")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"{n} peringatan identik 27–30 Sep (5 cell KWG-1082 dibuang dari siteref → tanpa site_id; hari hourly "
                    "< 24 jam); run() jalur store kini ikut mencatat diagnosa") if not bad else ("FAIL", "; ".join(bad[:3]))


@gate("G7.10", "migrasi 4/…: cek site tanpa KPI (TQL remaining SSH) dari store = arsip lama")
def g_site_kpi():
    from core import workable_daily as WD
    bad = []
    t = Path(tempfile.mkdtemp())
    peta, _ = _arsip_ganda(t)
    n = 0
    for tgl in ("2026-09-27", "2026-09-28", "2026-09-29", "2026-09-30"):
        a, sa = WD.site_ber_kpi(t / "lama", tgl)                       # kpi_root kosong → arsip lama
        b, sb = WD.site_ber_kpi(t / "kosong", tgl, t / "kpi", peta)
        n += len(a)
        if a != b or (sa, sb) != ("arsip PMOWS lama", "store bersama") and tgl != "2026-09-30":
            bad.append(f"{tgl}: lama {sorted(a)} ({sa}) ≠ store {sorted(b)} ({sb})")
    c, sc = WD.site_ber_kpi(t / "lama", "2026-09-27", t / "kpi_kosong", peta)
    if sc != "arsip PMOWS lama" or not c:
        bad.append("cadangan arsip lama bila store tidak punya tanggal itu")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"{n} site×hari identik 27–30 Sep (store bila punya tanggal itu, selain itu arsip lama); UI 'TQL remaining "
                    "SSH' memakai WD.site_ber_kpi") if not bad else ("FAIL", "; ".join(bad[:3]))


@gate("G7.11", "migrasi 5/…: grain otomatis draf SSH dari store = arsip lama (1h store = 1H draf; BH yang hanya ada di arsip lama tetap terlihat)")
def g_grain():
    from core.ssh import draft
    bad = []
    t = Path(tempfile.mkdtemp())
    _arsip_ganda(t)
    hasil = {}
    for tech in ("4G_XL", "4G_SF"):
        a = draft.pilih_grain(t / "lama", None, tech)
        b = draft.pilih_grain(None, t / "kpi", tech)
        c = draft.pilih_grain(t / "lama", t / "kpi", tech)
        hasil[tech] = (a[0], b[0])
        if a[0] != b[0] or a[1] != b[1] or b[2] != "store bersama" or c[2] != "store bersama":
            bad.append(f"{tech}: lama {a} ≠ store {b} / gabung {c}")
    (t / "lama" / "tech=4G_XL" / "grain=BH").mkdir(parents=True)
    d = draft.pilih_grain(t / "lama", t / "kpi", "4G_XL")
    if "BH" not in d[1] or "arsip PMOWS lama" not in d[2] or d[0] != "1H":
        bad.append(f"BH dari arsip lama: {d}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"grain otomatis identik {hasil} (store 1h → 1H); BH (belum dimigrasi) tetap terlihat dari arsip lama, "
                    "tidak dipilih otomatis") if not bad else ("FAIL", "; ".join(bad))


@gate("G7.12", "migrasi 6/…: kalender cakupan — kolom arsip lama hanya untuk tanggal yang belum ada di store; Request tidak membaca arsip lama")
def g_kalender():
    import inspect
    from datetime import date
    from core import arsip_kpi as A, request as RQ
    bad = []
    t = Path(tempfile.mkdtemp())
    _arsip_ganda(t)
    d0, d1 = date(2026, 9, 27), date(2026, 9, 30)
    k1, kal1, _ = A.cakupan(t / "kpi", d0, d1, t / "lama")
    if any(k.startswith("PMOWS-lama") for k in k1) or not any(k.startswith("PMOWS 4G_XL") for k in k1):
        bad.append(f"semua tanggal ada di store, kolom lama tetap muncul: {k1}")
    for f in (t / "kpi" / "source=PMOWS" / "tech=4G_XL" / "grain=1h" / "date=2026-09-28").glob("*.parquet"):
        f.unlink()
    k2, kal2, _ = A.cakupan(t / "kpi", d0, d1, t / "lama")
    lama = [k for k in k2 if k.startswith("PMOWS-lama")]
    hari = sorted(d for d, v in kal2.items() if any(x.startswith("PMOWS-lama") for x in v))
    if lama != ["PMOWS-lama 4G_XL 1h (belum di store)"] or hari != [date(2026, 9, 28)]:
        bad.append(f"tanggal hilang dari store: kolom {lama}, hari {hari}")
    src = inspect.getsource(RQ.hitung)
    badan = src.split('"""', 2)[2]
    if "pmows_archive" in badan:
        bad.append("request.hitung masih memakai pmows_archive")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", "store lengkap → tanpa kolom 'PMOWS-lama'; tanggal 28 Sep dihapus dari store → kolom 'PMOWS-lama 4G_XL 1h "
                    "(belum di store)' hanya untuk 28 Sep; request.hitung tidak membaca arsip lama (sejak F5)")         if not bad else ("FAIL", "; ".join(bad))


@gate("G7.13", "migrasi 7/…: grain BH PMOWS di store (ingest + migrasi arsip lama) dan KPI BH draf SSH dari store = arsip lama")
def g_bh():
    import duckdb
    import pandas as pd
    from core import arsip_kpi as A
    from core.archive import ingest as I
    from core.ssh import draft
    bad = []
    t = Path(tempfile.mkdtemp())
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    grain = {}
    for f in ("ssv_cl43_BH_4G.csv", "ssv_cl43_Day_4G.csv"):
        with contextlib.redirect_stdout(io.StringIO()):
            I.ingest_one(FX / f, cat, t / "lama", None, "ssv", False, False)
        r = A.ingest_csv(FX / f, t / "kpi", log=q, tech_pmows="4G_XL")
        grain[f] = r["grain"]
    if grain != {"ssv_cl43_BH_4G.csv": "bh", "ssv_cl43_Day_4G.csv": "1d"}:
        bad.append(f"grain store: {grain}")
    A.migrasi_pmows(t / "lama", t / "mig", dry_run=False, log=q)
    con = duckdb.connect()
    a = A.view(con, t / "kpi", "4G_XL", "bh", "a", "PMOWS")
    b = A.view(con, t / "mig", "4G_XL", "bh", "b", "PMOWS")
    beda = sum(con.execute(f'SELECT COUNT(*) FROM a JOIN b USING (waktu, ne) WHERE abs(a."{c}" - b."{c}") > 1e-6 * '
                           f'greatest(1, abs(b."{c}")) OR (a."{c}" IS NULL) <> (b."{c}" IS NULL)').fetchone()[0] for c in a if c in b)
    na, nb = (con.execute(f"SELECT COUNT(*) FROM {v}").fetchone()[0] for v in ("a", "b"))
    con.close()
    if beda or na != nb or not na:
        bad.append(f"BH langsung ≠ migrasi ({na}/{nb}, {beda} sel)")
    here = ROOT / "core" / "ssh"
    P = pd.read_csv(FX / "ssv_cl43_passfail.csv")
    n_kpi, pesan = 0, []

    def norm(v):
        if isinstance(v, float):
            return round(v, 9)
        if isinstance(v, dict):
            return {k: norm(x) for k, x in v.items()}
        if isinstance(v, (list, tuple)):
            return [norm(x) for x in v]
        return v
    for tw in P["Final TowerID"]:
        site = tw + ("|JAW-JB-CBI-8639" if tw == "JAW-JB-CBI-0362" else "")
        args = (here / "profil_ssh_4g_EXP.csv", here / "kpi_mapping_4g.csv", ("2026-08-19", "2026-08-20"),
                ("2026-09-30", "2026-10-01"), site, "4G_XL", "1d")
        with contextlib.redirect_stdout(io.StringIO()):
            ra = draft.build(t / "lama", *args)
            rb = draft.build(t / "kosong", *args, kpi_root=t / "kpi", log=pesan.append)
        bh_l = {x["kpi"]: x for x in ra[0] if "kpi" in x and "BH" in str(x.get("sumber", "")) or
                x.get("kpi") in ("RRC Connected User", "DL User Throughput", "UL User Throughput")}
        if norm(ra[0]) != norm(rb[0]):
            d = [x.get("kpi") for x, y in zip(ra[0], rb[0]) if norm(x) != norm(y)]
            bad.append(f"{tw}: draf beda di {d[:4]}")
        n_kpi += len(bh_l)
    if not any("BH: dari store bersama" in m for m in pesan):
        bad.append(f"BH tidak dibaca dari store: {pesan[:2]}")
    g_, ada_, _ = draft.pilih_grain(None, t / "kpi", "4G_XL")
    if "BH" not in ada_ or g_ != "1d":
        bad.append(f"pilih_grain store: {g_} {ada_}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"tarikan BH SSV CL43 → store grain bh ({na} baris) = migrasi arsip lama; draf {len(P)} site identik "
                    f"(arsip lama vs store, termasuk {n_kpi} baris KPI BH: RRC User / User Throughput, versi penuh & SSV)")         if not bad else ("FAIL", "; ".join(bad[:3]))


@gate("G7.14", "migrasi selesai: penulisan ganda dihentikan, arsip lama read-only (tidak dihapus), batal batch di store")
def g_tutup():
    import os
    import stat
    from datetime import date
    import duckdb
    import pandas as pd
    from core import arsip_kpi as A
    from core.archive import ingest as I
    bad = []
    t = Path(tempfile.mkdtemp())
    _arsip_ganda(t)
    n_lama = sum(1 for f in (t / "lama").rglob("*") if f.is_file())
    n = A.kunci_arsip_lama(t / "lama", log=q)
    ro = all(not os.access(f, os.W_OK) for f in (t / "lama").rglob("*.parquet"))
    if n != n_lama or not ro or not (t / "lama" / "_READONLY.txt").exists():
        bad.append(f"kunci: {n}/{n_lama} berkas, read-only {ro}")
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            I.ingest_one(GF / "input_kwg1082" / "20261002_4G_Hourly.csv", cat, t / "lama", None, "x", False, True)
        bad.append("ingest ke arsip lama read-only tidak ditolak")
    except PermissionError:
        pass
    if not A.migrasi_pmows(t / "lama", t / "mig", dry_run=True, log=q):
        bad.append("arsip lama read-only tidak terbaca (dry-run migrasi)")
    # batal batch di store: berkas harian + berkas kompak
    kat = [r for r in A.katalog(t / "kpi") if r["status"] == "aktif"]
    sf = next(r["batch"] for r in kat if r["tech"] == "4G_SF")
    with contextlib.redirect_stdout(io.StringIO()):
        A.kompaksi(t / "kpi", hari_ini=date(2026, 10, 14), log=q)           # 1h ≤ 30 hari → satu berkas part-c per hari
    con = duckdb.connect()
    A.view(con, t / "kpi", "4G_SF", "1h", "s", "PMOWS")
    sebelum = con.execute("SELECT COUNT(*) FROM s").fetchone()[0]
    r = A.batal_batch(t / "kpi", sf, log=q)
    try:
        A.view(con, t / "kpi", "4G_SF", "1h", "s", "PMOWS")
        sesudah = con.execute("SELECT COUNT(*) FROM s").fetchone()[0]
    except FileNotFoundError:
        sesudah = 0
    A.view(con, t / "kpi", "4G_XL", "1h", "x", "PMOWS")
    xl = con.execute("SELECT COUNT(*) FROM x").fetchone()[0]
    con.close()
    st = {x["batch"]: x["status"] for x in A.katalog(t / "kpi")}
    if sesudah != 0 or r["rows_removed"] != sebelum or st.get(sf) != "batal" or not xl:
        bad.append(f"batal batch: sebelum {sebelum}, sesudah {sesudah}, dihapus {r['rows_removed']}, status {st.get(sf)}, XL {xl}")
    src = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    jaga = src.count('if s.get("tulis_arsip_lama", "0") == "1":')
    if src.count("pm.ingest_one(") != 2 or jaga != 2 or '"tulis_arsip_lama": "0"' not in src:
        bad.append(f"UI: ingest_one {src.count('pm.ingest_one(')}×, dijaga saklar {jaga}×")
    for f in (t / "lama").rglob("*"):
        if f.is_file():
            os.chmod(f, stat.S_IWRITE | stat.S_IREAD)
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"arsip lama {n} berkas read-only + _READONLY.txt (tidak dihapus; tetap terbaca, ingest lama ditolak); "
                    f"tarikan baru hanya ke store (saklar rollback tulis_arsip_lama = '0'); batal batch store: {sebelum:,} baris "
                    "SF dari berkas kompak hilang, katalog 'batal', XL utuh") if not bad else ("FAIL", "; ".join(bad[:4]))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_band, g_template, g_disk, g_lingkup, g_keluaran, g_diagnosa, g_site_kpi, g_grain, g_kalender, g_bh, g_tutup]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    if "--detail" in sys.argv:
        import json
        for k, v in DETAIL.items():
            print(f"--- {k}")
            if isinstance(v, dict):
                for kk, vv in v.items():
                    print(f"  {kk}: {json.dumps(vv, ensure_ascii=False)}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
