#!/usr/bin/env python3
"""tests/run_gates_f6.py — gerbang F6: Submission Plan, Workable multi-hari, data hygiene mentah per cluster."""
from __future__ import annotations

import io
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FX = ROOT / "tests" / "fixtures" / "f6"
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


def versi_lama(fn):
    """Gerbang yang mengunci angka ATURAN LAMA (sebelum PIC 13 Okt) — mis. fakta plan 'Workable by KPI = app 11 Okt'."""
    def w():
        from core import workable_daily as WD
        with WD.aturan(**WD.VERSI_LAMA):
            return fn()
    return w


def _workable(tracker, tanggal, snap=None, **kw):
    from core import ssh_tracker as ST, workable_daily as WD, workable_prs as WP
    df = WP.baca(sorted(FX.glob("4G_Workable_Daily_IP*.csv")), tanggal, log=q)
    ssh, _ = ST.read(FX / tracker)
    h, _, _ = WD.run_remaining(Path(tempfile.mkdtemp()) / "kosong", ssh, tanggal, snap, log=q, per_band=WP.per_band(df, log=q))
    return h


@gate("G6.1", "SSH Tracker hygiene: format lama '05.1. …' dan baru 'Open_/Closed_<kode>_<detail>' terbaca; Closed_ = Admin/Doc (opsi)")
def g_hygiene():
    from core import ssh_tracker as ST, workable_daily as WD
    bad = []
    kasus = {"Open_05.1. SA Alarm Issue_RET 29-Sep: Alarm // SA Alarm 12-Oct: License on Trial":
             ("Open", "05.1. SA Alarm Issue", "RET 29-Sep: Alarm // SA Alarm 12-Oct: License on Trial"),
             "Closed_00. Clear_Hygiene Clear": ("Closed", "00. Clear", "Hygiene Clear"),
             "Open_02.1. Low Band_0": ("Open", "02.1. Low Band", ""),
             "Open_05.1. SA Alarm Issue": ("Open", "05.1. SA Alarm Issue", ""),
             "05.1. SA Alarm Issue": (None, "05.1. SA Alarm Issue", "")}
    for t, harap in kasus.items():
        if ST.urai_hygiene(t) != harap:
            bad.append(f"urai {t[:30]} → {ST.urai_hygiene(t)}")
    tiers = ST.load_tiers()
    if ST.tier_of("Open_05.1. SA Alarm Issue_x", tiers)[0] != "Sedang" or ST.tier_of("Open_01.1. Full Cross Feeder_x", tiers)[0] != "Sulit" \
            or ST.tier_of("Closed_05.1. SA Alarm Issue_x", tiers)[0] != "Mudah" \
            or ST.tier_of("Closed_05.1. SA Alarm Issue_x", tiers, closed_admin=False)[0] != "Sedang":
        bad.append("tier_of format baru / opsi Closed")
    d12, _ = ST.read(FX / "remaining_SSH_12oct_update2.xlsx")
    d13, _ = ST.read(FX / "remaining_SSH_13oct_update2.xlsx")
    k12, k13 = ST.kolom_hygiene(ST.remaining(d12)), ST.kolom_hygiene(ST.remaining(d13))
    if k12[0] != "Issue Subcategory" or not k12[1].startswith("lama") or not k13[1].startswith("baru"):
        bad.append(f"deteksi kolom {k12} {k13}")
    logs = []
    h12 = _workable("remaining_SSH_12oct_update2.xlsx", "2026-10-11")
    h13 = None
    WD_log = []
    from core import workable_prs as WP
    df = WP.baca(sorted(FX.glob("4G_Workable_Daily_IP*.csv")), "2026-10-12", log=q)
    h13, _, _ = WD.run_remaining(Path(tempfile.mkdtemp()) / "k", d13, "2026-10-12", None, log=WD_log.append,
                                 per_band=WP.per_band(df, log=q))
    if any("belum dipetakan" in m for m in WD_log):
        bad.append("ada kode belum dipetakan: " + next(m for m in WD_log if "belum dipetakan" in m)[:120])
    if not any("format baru" in m and "Issue Subcategory" in m for m in WD_log):
        bad.append("log tidak mencatat kolom/format tracker")
    e13 = WD.engineering(h13)
    hyg13 = e13["Hygiene Class"].value_counts().to_dict()
    if len(hyg13) < 3 or e13["Hygiene Class"].eq("Remote (OSS)").all():
        bad.append(f"Hygiene Class 13 Okt {hyg13}")
    if not e13["Hygiene Detail"].astype(str).str.len().gt(0).any() or e13["Issue Subcategory"].astype(str).str.startswith(("Open_", "Closed_")).any():
        bad.append("Hygiene Detail kosong / awalan Open_/Closed_ masih di Issue Subcategory")
    # format tidak boleh mengubah tingkat: site yang kodenya sama di 12 & 13 Okt → Hygiene sama
    a = h12.set_index("Site")[["Issue Subcategory", "Hygiene"]]
    b = h13.set_index("Site")[["Issue Subcategory", "Hygiene"]]
    j = a.join(b, lsuffix="12", rsuffix="13", how="inner")
    j = j[j["Issue Subcategory12"] == j["Issue Subcategory13"]]
    beda = j[j["Hygiene12"] != j["Hygiene13"]]
    if len(j) < 100 or len(beda):
        bad.append(f"tingkat beda antar format untuk kode sama: {len(beda)}/{len(j)}")
    p13 = e13["Priority Class"].value_counts().to_dict()
    return ("PASS", f"pengurai 5 kasus; 12 Okt: Issue Subcategory format lama (status Open/Closed dari kolom Hygiene); 13 Okt: format "
                    f"baru; {len(j)} site kode sama → tingkat sama; 13 Okt Hygiene {hyg13} · Priority {p13}; Closed_ OFF → tier kode") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


def _status_hari_csv(sites):
    from core import workable_daily as WD, workable_prs as WP
    from core.runtime import DataTidakAda
    amb = WD.load_ambang()
    fs = sorted(FX.glob("4G_Workable_Daily_IP*.csv"))

    def f(d):
        try:
            dd = WP.baca(fs, d, log=q)
        except DataTidakAda:
            return None
        pb = WP.per_band(dd[dd["site"].isin(sites)], log=q)
        return WD.nilai_site(pb, amb).set_index("Site")["Status"].astype(str).to_dict()
    return f


@gate("G6.2", "(aturan lama) Workable multi-hari: KPI Status H-1/H-2/H-3 dari arsip (hari kosong = NO DATA), PASS streak, Stabil = PASS 3 hari")
@versi_lama
def g_multi():
    import duckdb
    import pandas as pd
    from core import arsip_kpi as A, workable_daily as WD, workable_prs as WP
    bad = []
    # arsip Parquet = CSV untuk pembacaan Workable
    root = Path(tempfile.mkdtemp())
    for f in sorted(FX.glob("4G_Workable_Daily_IP*.csv")):
        A.ingest(f, root, log=q)
    fs = sorted(FX.glob("4G_Workable_Daily_IP*.csv"))
    a = WP.per_band(WP.baca_arsip(root, "2026-10-11"), log=q).set_index(["site", "band"])
    b = WP.per_band(WP.baca(fs, "2026-10-11", log=q), log=q).set_index(["site", "band"])
    sel = max(float((a[k] - b[k]).abs().max()) for k in ("SE", "CQI", "Rank2", "QPSK"))
    if len(a) != len(b) or sel > 1e-9:
        bad.append(f"baca_arsip ≠ baca CSV ({len(a)}/{len(b)}, selisih {sel:g})")
    # 12 Okt: H-2 = 11 Okt ada, H-3 = 10 Okt tidak ada → NO DATA
    h = _workable("remaining_SSH_13oct_update2.xlsx", "2026-10-12")
    r = WD.riwayat_status(h, "2026-10-12", _status_hari_csv(set(h["Site"])))
    e = WD.engineering(r)
    if not (e["KPI Status H-3"] == "NO DATA").all():
        bad.append(f"H-3 (10 Okt, tanpa data) bukan NO DATA: {e['KPI Status H-3'].value_counts().to_dict()}")
    if not (e["KPI Status H-1"] == e["KPI Status"]).all():
        bad.append("H-1 ≠ KPI Status")
    s2 = (e["KPI Status H-1"] == "PASS") & (e["KPI Status H-2"] == "PASS")
    if not ((r.loc[s2, "PASS streak"] == 2).all() and r["PASS streak"].max() <= 2 and not r["Stabil"].eq("ya").any()):
        bad.append("streak/Stabil 12 Okt salah (maks 2 karena 10 Okt kosong)")
    berubah = int((e["KPI Status H-1"] != e["KPI Status H-2"]).sum())
    # 9 Okt: 6–9 Okt ada → streak bisa 4, Stabil muncul
    h9 = _workable("remaining_SSH_12oct_update2.xlsx", "2026-10-09")
    r9 = WD.riwayat_status(h9, "2026-10-09", _status_hari_csv(set(h9["Site"])))
    n_st = int(r9["Stabil"].eq("ya").sum())
    if not n_st or r9["PASS streak"].max() != 4 or (r9.loc[r9["Stabil"] == "ya", "PASS streak"] < 3).any():
        bad.append(f"9 Okt: streak maks {r9['PASS streak'].max()} (harap 4), Stabil {n_st}")
    shutil.rmtree(root, ignore_errors=True)
    return ("PASS", f"arsip Parquet = CSV (selisih {sel:g}); 12 Okt: H-3 (10 Okt) NO DATA untuk semua, streak maks 2, "
                    f"{berubah} site status berubah 11→12 Okt; 9 Okt: streak maks 4, {n_st} site Stabil") if not bad \
        else ("FAIL", "; ".join(bad[:4]))


@gate("G6.A1", "migrasi bertahap 1/…: Workable (jalur PMOWS) membaca store bersama = arsip lama (paritas fetch + status, 3 hari)")
def g_a1():
    import contextlib
    import io as _io
    import pandas as pd
    from core import arsip_kpi as A, workable_daily as WD
    from core.archive import ingest as I
    from core.ssh import siteref_tool
    GF = ROOT / "tests" / "golden_f1" / "data"
    t = Path(tempfile.mkdtemp())
    fs = [GF / "input_kwg1082" / "20261002_4G_Hourly.csv", GF / "input_kwg1082" / "20261002_4G_Hourly_SF.csv"]
    ref = t / "sr.parquet"
    siteref_tool.convert(GF / "siteref_cache_all_cluster.json", ref)
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    for f in fs:
        with contextlib.redirect_stdout(_io.StringIO()):
            I.ingest_one(f, cat, t / "lama", ref, "a1", False, False)
        A.ingest(f, t / "kpi", log=q)
    peta = pd.read_parquet(ref).rename(columns={"entity": "cell", "site_id": "tower"})[["cell", "tower", "cluster"]]
    bad, n = [], 0
    kunci = ["tech", "site", "band", "indicator_name"]
    for tgl in ("2026-09-27", "2026-09-28", "2026-09-29"):
        a = WD.fetch(t / "lama", tgl).assign(band=lambda x: x["band"].astype(str))
        b = WD.fetch_store(t / "kpi", tgl, peta).assign(band=lambda x: x["band"].astype(str))
        m = a.merge(b, on=kunci, how="outer", suffixes=("_l", "_b"), indicator=True)
        sel = ((m["total_l"] - m["total_b"]).abs() / m["total_l"].abs().clip(lower=1)).max()
        if (m["_merge"] != "both").any() or sel > 1e-9 or (m["n_cell_l"] != m["n_cell_b"]).any() \
                or (m["total_l"].isna() != m["total_b"].isna()).any():
            bad.append(f"{tgl}: fetch beda ({m['_merge'].value_counts().to_dict()}, selisih {sel:g})")
        sa = WD.run(t / "lama", tgl, log=q)[0].set_index(["Site", "Tech"])["Status"].sort_index()
        sb = WD.run(t / "kosong", tgl, log=q, kpi_root=t / "kpi", peta=peta)[0].set_index(["Site", "Tech"])["Status"].sort_index()
        if not sa.equals(sb):
            bad.append(f"{tgl}: status {sa.to_dict()} ≠ {sb.to_dict()}")
        n += len(m)
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"{n} baris site×band×indikator identik (total, n_cell, nilai kosong tetap kosong → 'Data kurang' sama), "
                    "status XL/SF 27–29 Sep sama; arsip lama tetap ditulis (transisi)") if not bad else ("FAIL", "; ".join(bad[:3]))


@gate("G6.A2", "migrasi bertahap 2/…: draf SSH membaca store bersama = arsip lama (fetch, potongan SSV, draf lengkap XL & SF)")
def g_a2():
    import contextlib
    import io as _io
    import pandas as pd
    from core import arsip_kpi as A
    from core.archive import ingest as I
    from core.ssh import draft, siteref_tool
    GF = ROOT / "tests" / "golden_f1" / "data"
    here = ROOT / "core" / "ssh"
    t = Path(tempfile.mkdtemp())
    ref = t / "sr.parquet"
    siteref_tool.convert(GF / "siteref_cache_all_cluster.json", ref)
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    for f in ("20261002_4G_Hourly.csv", "20261002_4G_Hourly_SF.csv"):
        with contextlib.redirect_stdout(_io.StringIO()):
            I.ingest_one(GF / "input_kwg1082" / f, cat, t / "lama", ref, "a2", False, False)
        A.ingest(GF / "input_kwg1082" / f, t / "kpi", log=q)
    peta = pd.read_parquet(ref).rename(columns={"entity": "cell", "site_id": "tower"})[["cell", "tower", "cluster"]]

    def norm(v):                       # urutan penjumlahan float boleh beda (~1e-16)
        if isinstance(v, float):
            return round(v, 9)
        if isinstance(v, dict):
            return {k: norm(x) for k, x in v.items()}
        if isinstance(v, (list, tuple)):
            return [norm(x) for x in v]
        return v
    bad, n_f, n_k = [], 0, 0
    w = ("2026-09-27", "2026-09-28")
    for tech, site, mp in (("4G_XL", "JAW-JB-KWG-1082", "kpi_mapping_4g.csv"), ("4G_SF", "JAW-JB-KWG-8525", "kpi_mapping_4g_sf.csv")):
        for ssv in (False, True):
            a = draft.fetch(t / "lama", tech, "1H", w, site, cut_ssv=ssv)
            b = draft.fetch_store(t / "kpi", tech, "1H", w, site, cut_ssv=ssv, peta=peta)
            m = a.merge(b, on=["entity", "indicator_name"], how="outer", suffixes=("_l", "_b"), indicator=True)
            sel = ((m["total_l"] - m["total_b"]).abs() / m["total_l"].abs().clip(lower=1)).max()
            if not len(m) or (m["_merge"] != "both").any() or sel > 1e-9 or (m["n_jam_l"] != m["n_jam_b"]).any() \
                    or (m["total_l"].isna() != m["total_b"].isna()).any():
                bad.append(f"{tech} fetch{' SSV' if ssv else ''}: {m['_merge'].value_counts().to_dict()}, selisih {sel:g}")
            n_f += len(m)
        pesan = []
        with contextlib.redirect_stdout(_io.StringIO()):
            ra = draft.build(t / "lama", here / "profil_ssh_4g_EXP.csv", here / mp, ("2026-09-27", "2026-09-27"),
                             ("2026-09-29", "2026-09-29"), site, tech, "1H")
            rb = draft.build(t / "lama", here / "profil_ssh_4g_EXP.csv", here / mp, ("2026-09-27", "2026-09-27"),
                             ("2026-09-29", "2026-09-29"), site, tech, "1H", kpi_root=t / "kpi", peta=peta, log=pesan.append)
        if norm(ra[0]) != norm(rb[0]) or ra[1] != rb[1] or ra[2] != rb[2] or "store bersama" not in pesan[0]:
            bad.append(f"{tech} draf: beda ({len(ra[0])} vs {len(rb[0])} baris; {pesan[:1]})")
        n_k += sum(1 for x in ra[0] if "kpi" in x and (x.get("before") or x.get("after")))
    # jendela di luar store → arsip lama (transisi)
    pesan = []
    with contextlib.redirect_stdout(_io.StringIO()):
        draft.build(t / "lama", here / "profil_ssh_4g_EXP.csv", here / "kpi_mapping_4g.csv", ("2026-09-20", "2026-09-27"),
                    ("2026-09-29", "2026-09-29"), "JAW-JB-KWG-1082", "4G_XL", "1H", kpi_root=t / "kpi", peta=peta,
                    log=pesan.append)
    if "arsip PMOWS lama" not in pesan[0]:
        bad.append(f"cadangan arsip lama tidak dipakai: {pesan}")
    # siteref belum dimuat (peta kosong): cell XL tanpa tower di store → arsip lama, hasil tetap sama (G2.9)
    pesan = []
    args = (here / "profil_ssh_4g_EXP.csv", here / "kpi_mapping_4g.csv", ("2026-09-27", "2026-09-27"),
            ("2026-09-29", "2026-09-29"), "JAW-JB-KWG-1082", "4G_XL", "1H")
    with contextlib.redirect_stdout(_io.StringIO()):
        ra = draft.build(t / "lama", *args)
        rb = draft.build(t / "lama", *args, kpi_root=t / "kpi", peta=None, log=pesan.append)
    if norm(ra[0]) != norm(rb[0]) or not any("siteref belum dimuat" in x for x in pesan):
        bad.append(f"tanpa siteref: {pesan}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"fetch {n_f} baris cell×indikator identik (total, n_jam, kosong; juga potongan SSV ≤ 00:00); draf XL/SF "
                    f"identik ({n_k} KPI terisi); jendela belum lengkap di store → arsip lama; BH tetap arsip lama; "
                    "arsip lama tetap ditulis (transisi)") if not bad else ("FAIL", "; ".join(bad[:3]))


@gate("G6.3", "(aturan lama) Submission Plan: kolom dari nama kepala, Customer Site ID = Site ID Old, beda plan vs app, sheet 'Untuk Submission Plan'")
@versi_lama
def g_plan():
    import pandas as pd
    from core import ssh_tracker as ST, submission_plan as SP, workable_daily as WD
    bad = []
    plan, info = SP.baca(FX / "Submission_Plan_13-Oct_ZMG_Compile.xlsx")
    if len(plan) != 21 or info["prio_terbaru"] != "Prio 131026" or \
            not {"Workable by KPI", "ZMG Milestone", "PLO Workable", "Customer Site ID", "Cluster Name"} <= set(plan.columns):
        bad.append(f"baca plan: {len(plan)} site, prio {info['prio_terbaru']}, kolom {list(plan.columns)[:8]}")
    trk = pd.read_parquet(FX / "tracker_2026-10-12_subset.parquet")
    old = dict(zip(trk["Site ID Old"].astype(str), trk["Site ID Final"]))
    if old.get("ZJKT2_4210") != "JAW-JB-KWG-8535":
        bad.append("Customer Site ID ZJKT2_4210 ↛ JAW-JB-KWG-8535")
    d12, _ = ST.read(FX / "remaining_SSH_12oct_update2.xlsx")
    r12 = ST.remaining(d12)
    r12 = r12.assign(Site=ST.site_final(r12, trk))
    app11 = WD.engineering(_workable("remaining_SSH_12oct_update2.xlsx", "2026-10-11", trk))
    b = SP.bandingkan(plan, r12, trk, app11)
    n_rem, n_trk = int((b["Di remaining SSH"] == "ya").sum()), int((b["Di Master Tracker"] == "ya").sum())
    n_kpi = int((b["Workable by KPI (plan)"].str.upper() == b["KPI Status (app)"].str.upper()).sum())
    grt = b.set_index("Site ID XL").at["JAW-JB-GRT-0023", "Beda"]
    if (n_rem, n_trk, n_kpi) != (21, 20, 21) or "New Site" not in grt:
        bad.append(f"fakta 13 Okt: remaining {n_rem}/21, tracker {n_trk}/21, KPI {n_kpi}/21, GRT-0023 '{grt}'")
    d13, _ = ST.read(FX / "remaining_SSH_13oct_update2.xlsx")
    r13 = ST.remaining(d13)
    r13 = r13.assign(Site=ST.site_final(r13, trk))
    b13 = SP.bandingkan(plan, r13, trk, None).set_index("Site ID XL")
    if "plan lebih maju" not in b13.at["JAW-JB-CBI-8385", "Beda"]:
        bad.append(f"CBI-8385 milestone: '{b13.at['JAW-JB-CBI-8385', 'Beda']}'")
    h = _workable("remaining_SSH_13oct_update2.xlsx", "2026-10-12", trk)
    h = WD.riwayat_status(h, "2026-10-12", _status_hari_csv(set(h["Site"])))
    u = SP.untuk_plan(plan, WD.engineering(h))
    if list(u["Site ID XL"]) != list(plan["Site ID XL"]) or u["KPI Status H-1"].isna().sum() > 1 \
            or list(u.columns)[:8] != ["Site ID XL", "KPI Status H-1", "KPI Status H-2", "KPI Status H-3", "PASS streak", "Stabil",
                                       "Failed KPI (value vs threshold)", "Priority Class"]:
        bad.append("sheet Untuk Submission Plan: urutan/kolom")
    berubah = int((u["KPI Status H-1"] != u["KPI Status H-2"]).sum())
    from core import inbox
    if inbox.detect(FX / "Submission_Plan_13-Oct_ZMG_Compile.xlsx").jenis != "SUBMISSION_PLAN":
        bad.append("inbox tidak mengenali Submission Plan")
    from openpyxl import load_workbook
    with tempfile.TemporaryDirectory() as td:
        o = WD.write(h, pd.DataFrame({"site": []}), "2026-10-12", Path(td) / "w.xlsx",
                     ekstra=[("Untuk Submission Plan", u), ("Beda plan vs app", b13.reset_index())])
        wb = load_workbook(o, read_only=True)
        nm = wb.sheetnames
        n_u = wb["Untuk Submission Plan"].max_row
        wb.close()
        if nm[:3] != ["Priority", "Untuk Submission Plan", "Beda plan vs app"] or n_u != 22:
            bad.append(f"Excel Workable: sheet {nm}, baris plan {n_u}")
    return ("PASS", f"21 site (Prio terbaru {info['prio_terbaru']}); remaining 12 Okt {n_rem}/21, Master Tracker {n_trk}/21 "
                    f"(GRT-0023 New Site), Workable by KPI = app 11 Okt {n_kpi}/21; vs SSH Tracker 13 Okt: CBI-8385 milestone "
                    f"plan lebih maju; Untuk Submission Plan urut plan, {berubah}/21 site berubah status 11→12 Okt") if not bad \
        else ("FAIL", "; ".join(bad[:4]))


def _prs_csv(path, report, kepala, rows):
    """CSV hasil report PRS sintetis (pembuka nama report / Save Time / User Name, lalu tabel)."""
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(f"{report}\nSave Time :2026-10-12 20:00:00\nUser Name :gate\n\n" + ",".join(kepala) + "\n")
        for r in rows:
            f.write(",".join(str(x) for x in r) + "\n")


@gate("G6.4", "hygiene mentah per cluster: template terjadwal, ASM per sector equipment, BH per cell (bh_driver), satu Excel per cluster")
def g_hygiene_mentah():
    # F8-5: BH tidak aktif di app (data mentah sesuai grain tarikan); logikanya tetap diuji di sini dengan BH_AKTIF = True
    from core import hygiene_mentah as _HM
    _HM.BH_AKTIF = True
    try:
        return _g_hygiene_mentah()
    finally:
        _HM.BH_AKTIF = False


def _g_hygiene_mentah():
    from datetime import date
    import pandas as pd
    from openpyxl import load_workbook
    from core import arsip_kpi as A, hygiene_mentah as HM
    from core.prs import scheduled as SC
    bad = []
    t = Path(tempfile.mkdtemp())
    # 1. template terjadwal hygiene
    with _io_silent():
        fs = SC.tulis_semua(t / "tpl")
    for ip in ("69", "197"):
        for nm, (tech, _, names, grain) in SC.HYGIENE.items():
            p = t / "tpl" / f"{nm}_IP{ip}.xml"
            if not p.exists():
                bad.append(f"template {p.name} tidak ada")
                continue
            x = p.read_text(encoding="utf-8")
            m = SC.periksa(x)
            obj = {"4G": "LTECell", "5G": "NRCell", "4G_SEQ": "CellSEqm"}[tech]
            if m or f'objTypeId="{obj}"' not in x or x.count("<counter ") != len(names) or \
                    f'timeDimType="{grain}"' not in x or 'viewType="BYLEVEL"' not in x or 'viewType="BYVIEW"' in x:
                bad.append(f"{p.name}: {m or 'objek/counter/grain salah'}")
    # 2a. BERKAS NYATA 14 Okt (potongan, tests/fixtures/f7): 4G_ASM_RSSI (ASM = CellSEqm tanpa Cell Name, RSSI) DAY +
    #     RSSI 5G per jam tanpa pembuka & tanpa counter user → deteksi, ingest, kunci ASM, cadangan harian / rata-rata 24 jam
    from core import inbox as IB
    F7 = ROOT / "tests" / "fixtures" / "f7"
    nyata = t / "kpi_nyata"
    det = {}
    for f in sorted(F7.glob("*.csv")):
        d = IB.detect(f)
        r = A.ingest_csv(f, nyata, log=q)
        det[f.name] = (d.jenis, d.tech, r["tech"], r["grain"], r["baris"])
    asm = [v for k, v in det.items() if "(ASM)" in k]
    if not asm or any(v[:4] != ("PRS_RESULT", "4G_SEQ", "4G_SEQ", "1d") for v in asm)             or det["RSSI_20261014_081953_5G.csv"][:4] != ("PRS_QUERY", "5G", "5G", "1h"):
        bad.append(f"berkas nyata: {det}")
    import duckdb
    con = duckdb.connect()
    A.view(con, nyata, "4G_SEQ", "1d", "s", "PRS")
    n_liw = con.execute("SELECT COUNT(*) FROM s WHERE ne LIKE '%SUM-LA-LIW-0020%'").fetchone()[0]
    rep5 = {r["report"] for r in A.katalog(nyata)}
    con.close()
    if n_liw != sum(1 for f in F7.glob("*(ASM).csv") for l in f.read_text(encoding="utf-8-sig").splitlines()
                    if "SUM-LA-LIW-0020" in l) or "RSSI_5G" not in rep5:
        bad.append(f"kunci ASM (eNodeB pindah ID) {n_liw} baris / nama report {rep5}")
    tw = {"JAW-JB-KWG-8535": "PLAN A", "JAW-JB-CBI-8385": "PLAN B", "BAL-BA-MGW-0067": "INDOOR"}
    data = HM.ambil(nyata, "2026-10-13", "2026-10-13", list(tw), log=q)
    lab = {k: set(v["bh_driver"]) if "bh_driver" in v else set() for k, v in data.items()}
    if lab.get("4G_ASM_BH") != {HM.HARIAN_BH} or lab.get("4G_RSSI_BH") != {HM.HARIAN_BH}             or lab.get("5G_RSSI_BH") != {HM.RATA24} or "4G_TA" in data             or not (data["5G_RSSI_BH"]["jam"] == 24).all() or "Local cell ID" not in data["4G_ASM_BH"]:
        bad.append(f"hygiene mentah berkas nyata: {lab} {list(data)}")
    nyata_txt = (f"berkas nyata 14 Okt: ASM {sum(v[4] for v in asm)} baris (CellSEqm, DAY, NIL = kosong, eNodeB pindah ID "
                 f"tetap 2 baris), RSSI 5G {det['RSSI_20261014_081953_5G.csv'][4]} baris per jam → report RSSI_5G; ekspor: "
                 f"ASM/4G RSSI harian (bukan BH), 5G rata-rata 24 jam (tanpa counter user)")
    # 2b. BH per jam — SINTETIS sampai ada tarikan hourly nyata (4G_ASM_Hourly / 4G_KPI_Hourly_Core / 5G_RSSI_Hourly)
    # 2. CSV sintetis: site A & B di plan, C tidak; 2 cell per site; ASM 2 sector equipment per cell; 5G hanya di A
    situs = {"A": "JAW-JB-KWG-8535", "B": "JAW-JB-CBI-8385", "C": "JAW-JB-BKS-0001"}
    ne = {k: f"X{k}_LTE#{v}#MC" for k, v in situs.items()}
    bh = {("A", 1): 19, ("A", 2): 20, ("B", 1): 8, ("B", 2): 12, ("C", 1): 3, ("C", 2): 4}
    jam = [f"2026-10-11 {h:02d}:00" for h in range(24)]
    rows = [[w, ne[k], "CELL_FDD", f"{k}_C{c}", c, f"F{k}", "100%", 5 + (50 if h == bh[(k, c)] else h % 5),
             f"{-110 + h / 10:.1f}"] for k in situs for c in (1, 2) for h, w in enumerate(jam)]
    _prs_csv(t / "4G_KPI_Hourly_Core_IP69_Query_Result_20261012200000001(4G_KPI_Hourly_Core).csv", "4G_KPI_Hourly_Core_IP69",
             ["Start Time", "eNodeB Name", "Cell FDD TDD Indication", "Cell Name", "LocalCell Id", "eNodeB Function Name",
              "Integrity", "L.Traffic.User.Avg", "L.UL.Interference.Avg(dBm)"], rows)
    rows = [[w, ne[k], c, s, 100 + c, "100%"] + [f"{-118 + h / 10 + a + s:.1f}" for a in range(8)]
            for k in situs for c in (1, 2) for s in (0, 1) for h, w in enumerate(jam)]
    _prs_csv(t / "4G_ASM_Hourly_IP69_Query_Result_20261012200000002(4G_ASM_Hourly).csv", "4G_ASM_Hourly_IP69",
             ["Start Time", "eNodeB Name", "Local cell ID", "Sector equipment ID", "eNodeB ID Configured with Sector Equipment",
              "Integrity"] + HM.ASM, rows)
    rows = [["2026-10-11", ne[k], "CELL_FDD", f"{k}_C{c}", c, f"F{k}", "100%"] + [100 * (12 - i) + c for i in range(12)]
            for k in situs for c in (1, 2)]
    _prs_csv(t / "4G_TA_Daily_IP69_Query_Result_20261012200000003(4G_TA_Daily).csv", "4G_TA_Daily_IP69",
             ["Date", "eNodeB Name", "Cell FDD TDD Indication", "Cell Name", "LocalCell Id", "eNodeB Function Name",
              "Integrity"] + HM.TA4, rows)
    gne = f"XA_NR#{situs['A']}#"
    rows = [[w, gne, f"A_N{c}", c, "GA", "100%", f"{-112 + h / 10:.1f}", 3 + (40 if h == 18 + c else 0)]
            for c in (1, 2) for h, w in enumerate(jam)]
    _prs_csv(t / "5G_RSSI_Hourly_IP69_Query_Result_20261012200000004(5G_RSSI_Hourly).csv", "5G_RSSI_Hourly_IP69",
             ["Start Time", "gNodeB Name", "Cell Name", "NR Cell ID", "gNodeB Function Name", "Integrity",
              "N.UL.NI.Avg(dBm)", "N.User.RRCConn.Avg"], rows)
    rows = [["2026-10-11", gne, f"A_N{c}", c, "GA", "100%"] + [10 * (16 - i) for i in range(16)] for c in (1, 2)]
    _prs_csv(t / "5G_TA_Daily_IP69_Query_Result_20261012200000005(5G_TA_Daily).csv", "5G_TA_Daily_IP69",
             ["Date", "gNodeB Name", "Cell Name", "NR Cell ID", "gNodeB Function Name", "Integrity"] + HM.TA5, rows)
    kpi = t / "kpi"
    masuk = {}
    for f in sorted(t.glob("*.csv")):
        r = A.ingest_csv(f, kpi, log=q)
        masuk[r["report"]] = (r["tech"], r["grain"], r["baris"])
    harap = {"4G_KPI_Hourly_Core": ("4G", "1h", 144), "4G_ASM_Hourly": ("4G_SEQ", "1h", 288),
             "4G_TA_Daily": ("4G", "1d", 6), "5G_RSSI_Hourly": ("5G", "1h", 48), "5G_TA_Daily": ("5G", "1d", 2)}
    if masuk != harap:
        bad.append(f"ingest: {masuk}")
    import duckdb
    con = duckdb.connect()
    A.view(con, kpi, "4G_SEQ", "1h", "s", "PRS")
    n_seq = con.execute("SELECT COUNT(*) FROM s").fetchone()[0]
    con.close()
    if n_seq != 288:
        bad.append(f"ASM: {n_seq} baris di view (harus 288: 2 sector equipment per cell tidak boleh tertimpa)")
    # 3. ekspor per cluster (C di luar plan)
    plan = {situs["A"]: "CL_ALPHA", situs["B"]: "CL BETA/2"}

    def cek_bh(files, ket):
        wbs = {Path(p).name: load_workbook(p, read_only=True) for p in files}
        nama = sorted(wbs)
        if nama != ["Hygiene_Mentah_CL_ALPHA_2026-10-11.xlsx", "Hygiene_Mentah_CL_BETA_2_2026-10-11.xlsx"]:
            bad.append(f"{ket}: berkas {nama}")
            return
        wa = wbs[nama[0]]
        tambah = [x for x in wa.sheetnames[len(HM.lembar()):-2]]          # F10-5: hasil mesin hitung kpi_trend per cell
        if wa.sheetnames[:len(HM.lembar())] != list(HM.lembar()) or wa.sheetnames[-2:] != ["Site tanpa data", "Source"]                 or not set(tambah) <= {"5G_NI_Harian", "Harian_4G_Cell", "Harian_5G_Cell"}:
            bad.append(f"{ket}: sheet {wa.sheetnames}")

        def df(wb, sh):
            r = list(wb[sh].values)
            return pd.DataFrame(r[1:], columns=r[0])
        r4 = pd.concat([df(w, "4G_RSSI_BH") for w in wbs.values()])
        jam4 = {(r["Cell Name"]): pd.Timestamp(r["Start Time"]).hour for _, r in r4.iterrows()}
        if jam4 != {f"{k}_C{c}": h for (k, c), h in bh.items() if k != "C"} or \
                list(r4.columns[:2]) != ["Tower ID", "Cluster"] or set(r4["bh_driver"]) != {"L.Traffic.User.Avg"}:
            bad.append(f"{ket}: 4G_RSSI_BH jam {jam4}")
        ra = pd.concat([df(w, "4G_ASM_BH") for w in wbs.values()])
        ok_asm = len(ra) == 8 and all(pd.Timestamp(r["Start Time"]).hour == bh[(r["Tower ID"][-4:] == "8535" and "A" or "B",
                                                                               int(r["Local cell ID"]))] for _, r in ra.iterrows())
        if not ok_asm or set(ra["bh_driver"]) != {"L.Traffic.User.Avg (cell 4G)"}:
            bad.append(f"{ket}: 4G_ASM_BH {len(ra)} baris / jam salah")
        r5 = df(wa, "5G_RSSI_BH")
        if sorted(pd.Timestamp(x).hour for x in r5["Start Time"]) != [19, 20]:
            bad.append(f"{ket}: 5G_RSSI_BH jam {list(r5['Start Time'])}")
        tb = df(wbs[nama[1]], "Site tanpa data")
        if tb.empty or tb.iloc[0]["5G_TA"] != "tidak ada data" or tb.iloc[0]["4G_TA"] != "ada":
            bad.append(f"{ket}: site tanpa data {tb.to_dict('records')}")
        if any((df(w, s)["Tower ID"] == situs["C"]).any() for w in wbs.values() for s in ("4G_TA", "4G_RSSI_BH")):
            bad.append(f"{ket}: site di luar plan ikut")
        for w in wbs.values():
            w.close()
    files, tanpa = HM.ekspor(kpi, "2026-10-11", "2026-10-11", plan, t / "out", log=q, pecah=True)
    cek_bh(files, "ekspor")
    # 4. kompaksi umur > 30 hari: hourly diringkas ke BH (ASM ikut BH cell 4G) → ekspor tetap sama
    with _io_silent():
        A.kompaksi(kpi, hari_ini=date(2026, 11, 20), log=q)
    bhf = sorted(kpi.glob("source=PRS/tech=4G_SEQ/grain=1h/date=*/part-bh-*.parquet"))
    n_bh = pd.read_parquet(bhf[0]) if bhf else pd.DataFrame()
    if len(n_bh) != 12 or set(n_bh.get("bh_driver", [])) != {"L.Traffic.User.Avg (cell 4G)"}:
        bad.append(f"kompaksi ASM: {len(n_bh)} baris (harus 12 = 6 cell × 2 sector equipment)")
    files, _ = HM.ekspor(kpi, "2026-10-11", "2026-10-11", plan, t / "out2", log=q, pecah=True)
    cek_bh(files, "sesudah kompaksi")
    pj = A.proyeksi(kpi)
    if not {("4G_SEQ", "1h"), ("5G", "1d"), ("5G", "1h")} <= set(pj) or not pj[("5G", "1d")].get("dugaan"):
        bad.append(f"proyeksi: {sorted(pj)}")
    shutil.rmtree(t, ignore_errors=True)
    gb = pj.get(("4G_SEQ", "1h"), {}).get("gb_tetap", 0)
    return ("PASS", f"{nyata_txt}; {len(SC.HYGIENE)} template × 2 IP lolos periksa (by NE, semua NE dipilih saat menjadwalkan; "
                    f"bukan custom view OSS); ingest 5 report (ASM 288 baris, 2 sector equipment/cell utuh); 2 Excel per "
                    f"cluster, site di luar plan tidak ikut; BH 4G RSSI/ASM/5G RSSI = jam user terbanyak per cell, "
                    f"bh_driver tercatat; site tanpa 5G tercatat; kompaksi >30 hari → ASM 12 baris BH, hasil sama; "
                    f"proyeksi ASM tetap {gb:.1f} GB") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G6.5", "TQL / XML PRS per cluster: satu berkas per cluster (nama = cluster), site dari plan / daftar, cadangan siteref")
def g_per_cluster():
    import json
    import re as _re
    import pandas as pd
    from core import per_cluster as PC, submission_plan as SP
    from core.prs import presets as P, xml_builder as B
    bad = []
    FX0, GF = ROOT / "tests" / "fixtures", ROOT / "tests" / "golden_f1" / "data"
    # 1. kelompok: plan dulu, siteref cadangan, lalu 'Tanpa cluster'; urutan site dipertahankan
    peta = pd.DataFrame({"tower": ["S1", "S2", "S3"], "cluster": ["REF_X", "REF_X", "REF_Y"], "cell": ["a", "b", "c"]})
    g = SP.per_cluster(["S3", "S1", "S2", "S9", "S1"], {"S1": "PLAN A"}, peta)
    if g != {"REF_Y": ["S3"], "PLAN A": ["S1"], "REF_X": ["S2"], "Tanpa cluster": ["S9"]}:
        bad.append(f"kelompok: {g}")
    plan, _ = SP.baca(FX / "Submission_Plan_13-Oct_ZMG_Compile.xlsx")
    gp = SP.per_cluster(list(plan["Site ID XL"]), SP.site_cluster(plan))
    if sum(map(len, gp.values())) != 21 or any(c == "Tanpa cluster" for c in gp):
        bad.append(f"plan: {({k: len(v) for k, v in gp.items()})}")
    # 2. TQL per cluster dari siteref golden (2 cluster)
    t = Path(tempfile.mkdtemp())
    c = json.loads((GF / "siteref_cache_all_cluster.json").read_text(encoding="utf-8"))
    tw_cl = {}
    for k, v in c["lookup"].items():
        tw_cl.setdefault(v["tower"], str(c["mo_to_cluster"].get(k, "")))
    cls = sorted({x for x in tw_cl.values() if x})[:2]
    sites = [s for s in sorted(tw_cl) if tw_cl[s] in cls][:12]
    pk = pd.DataFrame({"tower": list(tw_cl), "cluster": list(tw_cl.values())})
    grup = SP.per_cluster(sites, None, pk)
    h = PC.tql(grup, GF / "siteref_cache_all_cluster.json", t / "tql", log=q)
    from core.hygiene_mentah import nama_berkas
    if sorted(r["berkas"].name for r in h) != sorted(f"{nama_berkas(x)}.txt" for x in grup) or \
            sum(r["cocok"] for r in h) != len(sites):
        bad.append(f"TQL: {[(r['cluster'], r['cocok'], r['site']) for r in h]}")
    for r in h:                                   # isi tiap berkas hanya entitas cluster itu
        lain = [s for s in sites if s not in grup[r["cluster"]]]
        if any(s in r["berkas"].read_text(encoding="utf-8") for s in lain):
            bad.append(f"TQL {r['berkas'].name} memuat site cluster lain")
    # 3. XML per cluster dari whole-network fixture: nama berkas = cluster, objek hanya site cluster itu
    ex = [B.load_export(p) for p in sorted(FX0.glob("*_Cell_WholeNet*.csv"))]
    semua = sorted({s for e in ex for s in e.index})[:6]
    gx = {"CL A": semua[:3], "CL/B": semua[3:]}
    w = PC.xml(P.DEFAULT, gx, ex, t / "xml", "2026-10-12 00:00", "2026-10-12 23:59", log=q)
    for f in w:
        cl = "CL A" if f.name.startswith("CL_A_IP") else "CL/B" if f.name.startswith("CL_B_IP") else None
        if cl is None:
            bad.append(f"nama XML {f.name}")
            continue
        x = f.read_text(encoding="utf-8")
        if _re.search(r'<report name="([^"]*)"', x).group(1) != f.stem or \
                any(s in x for s in gx["CL/B" if cl == "CL A" else "CL A"]):
            bad.append(f"{f.name}: nama report / objek cluster lain")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"kelompok plan → siteref → 'Tanpa cluster'; plan 13 Okt {len(gp)} cluster/21 site; TQL {len(h)} berkas "
                    f"(<cluster>.txt, {len(sites)} site, tanpa campur); XML {len(w)} berkas <cluster>_IP…, nama report = "
                    "nama berkas, objek hanya site cluster itu") if not bad else ("FAIL", "; ".join(bad[:4]))


class _io_silent:
    def __enter__(self):
        import contextlib
        self._c = contextlib.redirect_stdout(io.StringIO())
        self._c.__enter__()

    def __exit__(self, *a):
        self._c.__exit__(*a)


def main():
    for g in (g_hygiene, g_multi, g_a1, g_plan, g_a2, g_hygiene_mentah, g_per_cluster):
        g()
    w = max(len(d) for _, d, _, _ in R)
    md = io.StringIO()
    for gid, d, st, det in R:
        print(f"{gid}  {st:8} {d:<{w}}  {det}")
        md.write(f"| {gid} | {d} | **{st}** | {det} |\n")
    if "--md" in sys.argv:
        (ROOT / "tests" / "GATE_F6.md").write_text(
            "# Gerbang F6\n\n| ID | Gerbang | Status | Detail |\n|---|---|---|---|\n" + md.getvalue(), encoding="utf-8")
    return 1 if any(st == "FAIL" for _, _, st, _ in R) else 0


if __name__ == "__main__":
    sys.exit(main())
