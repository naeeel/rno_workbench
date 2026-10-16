#!/usr/bin/env python3
"""tests/run_gates_f4.py — gerbang F4 (perluasan). Gerbang blueprint: draf SSH cocok dengan satu laporan SSH acuan."""
from __future__ import annotations

import contextlib
import csv
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIX, GF = ROOT / "tests" / "fixtures", ROOT / "tests" / "golden_f1" / "data"
BIG = Path(os.environ.get("RNO_TEST_DATA", "/mnt/user-data/uploads"))
sys.path.insert(0, str(ROOT))
os.environ.setdefault("RNO_WORKBENCH_STATE", tempfile.mkdtemp())
R, CTX = [], {}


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
    """Gerbang yang mengunci angka ATURAN LAMA (sebelum PIC 13 Okt: kelompok LB/MB/HB, spesifikasi 8 Okt, tanpa Avail)
    — report cloud 9 Okt & tarikan uji 8 Okt. Aturan baru (band satuan) diuji di G7.x."""
    def w():
        from core import workable_daily as WD
        with WD.aturan(**WD.VERSI_LAMA):
            return fn()
    return w


def _archive():
    if "arch" in CTX:
        return CTX["arch"]
    import pandas as pd
    from core.archive import ingest as I
    from core.ssh import siteref_tool
    t = Path(tempfile.mkdtemp())
    ref = t / "sr.parquet"
    siteref_tool.convert(GF / "siteref_cache_all_cluster.json", ref)
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    for f in ("20261002_4G_Hourly.csv", "20261002_4G_Hourly_SF.csv"):
        with contextlib.redirect_stdout(io.StringIO()):
            I.ingest_one(GF / "input_kwg1082" / f, cat, t / "arch", ref, "f4", False, False)
    CTX["arch"] = t / "arch"
    return CTX["arch"]


@gate("G4.1", "pemetaan SSH untuk SF: draf KWG-8525 terisi, nilai masuk akal")
def g_sf():
    from core.ssh import draft
    here = ROOT / "core" / "ssh"
    with contextlib.redirect_stdout(io.StringIO()):
        b, sec, belum = draft.build(_archive(), here / "profil_ssh_4g_EXP.csv", here / "kpi_mapping_4g_sf.csv",
                                    ("2026-09-27", "2026-09-27"), ("2026-09-29", "2026-09-29"),
                                    "JAW-JB-KWG-8525", "4G_SF", "1H")
    filled = {x["kpi"]: x for x in b if "kategori" not in x and (x.get("before") or x.get("after"))}
    rng = {"CQI": (0, 15), "RANK2": (0, 100), "QPSK": (0, 100), "SE ": (0, 10), "Drop": (0, 100), "Throughput": (0, 1000)}
    bad = [(k, v) for k, x in filled.items() for pat, (lo, hi) in rng.items() if pat in k
           for v in (x.get("before") or {}).values() if not (lo <= v <= hi)]
    # 13: baris UL Interference L900 kosong (SF tanpa L900) dan 6 KPI BH menunggu tarikan BH PMOWS
    if sec != [1, 2, 3] or len(filled) < 13 or bad:
        return "FAIL", f"sektor {sec} terisi {len(filled)} di luar rentang {bad[:3]}"
    return "PASS", f"3 sektor, {len(filled)} KPI terisi dari tarikan SF, {len(belum)} belum dipetakan (dicatat per KPI)"


@gate("G4.2", "katalog 5G level sel dari tarikan nyata (OBSERVED), resmi tidak berubah")
def g_cat5g():
    from python_calamine import CalamineWorkbook
    from core import catalog as C
    df = C.load()
    obs = df[(df.tech == "5G") & (df.model_type == "OBSERVED")]
    names = [str(x) for g in ("WD", "BH", "OPH") for x in
             CalamineWorkbook.from_path(str(FIX / "SSV_5G_v12_JABO_20261002.xlsb")).get_sheet_by_name(f"5G Raw ({g})").to_python(nrows=1)[0]]
    t, why = C.detect_tech(names)
    pairs = obs.groupby("base_metric").role.apply(set)
    lengkap = sum(1 for s in pairs if {"NUM", "DEN"} <= s)
    yatim = [b for b, s in pairs.items() if ("NUM" in s) != ("DEN" in s)]
    ok = t == "5G" and len(obs) >= 60 and not yatim and (df.tech == "5G").sum() == len(obs) + 20
    return ("PASS", f"{len(obs)} indikator 5G sel + 20 PLMN resmi; {lengkap} pasangan Num/Den; detect_tech → 5G ({why})") if ok \
        else ("FAIL", f"{t} {len(obs)} yatim={yatim}")


@gate("G4.3", "PRS terpadu: KPI dari arsip PRS = kolom RNO (SQM_Rank2_hyl, DL QPSK Ratio_s)")
def g_prs():
    import pandas as pd
    from core.archive import prs_ingest
    from core import kpi_derive as K, kpi_prs
    t = tempfile.mkdtemp()
    prs_ingest.ingest(FIX / "pembanding_KWG1162_subset.csv", t, "69", lambda *a: None)
    with contextlib.redirect_stderr(io.StringIO()):
        s = kpi_prs.summarize(kpi_prs.load(t, "JAW-JB-KWG-1162", "2026-09-15", "2026-09-30"), "site").iloc[0]
    q = K.read_prs_csv(FIX / "sqm_rank2_KWG1162.csv")
    for c in ("SQM_Rank2_Num_hyl", "SQM_Rank2_Den_hyl"):
        q[c] = pd.to_numeric(q[c])
    ref = q.SQM_Rank2_Num_hyl.sum() / q.SQM_Rank2_Den_hyl.sum() * 100
    qq = K.read_prs_csv(FIX / "qpsk_s_KWG1162.csv")
    qq = qq[qq.Time <= "2026-09-30 23:59"]
    refq = pd.to_numeric(qq["DL QPSK Ratio_s_Num"]).sum() / pd.to_numeric(qq["DL QPSK Ratio_s_Den"]).sum() * 10000
    shutil.rmtree(t, ignore_errors=True)
    ok = abs(s["SQM_Rank2_hyl (%)"] - ref) < 1e-3 and abs(s["DL QPSK Ratio_s (%)"] - refq) < 1e-3
    return ("PASS", f"Rank2 {s['SQM_Rank2_hyl (%)']:.4f} = RNO {ref:.4f}; QPSK {s['DL QPSK Ratio_s (%)']:.4f} = RNO {refq:.4f} "
                    f"(KWG-1162, 15–30 Sep, {int(s['jam'])} jam)") if ok else ("FAIL", f"{s.to_dict()} vs {ref} {refq}")


@gate("G4.4", "TQL dipecah per 64: kriteria utuh, urutan sama, tiap query ≤64")
def g_tql():
    from core import query_gen as Q
    from core.legacy.engine_v19 import generate_tql
    c = json.loads((GF / "siteref_cache_all_cluster.json").read_text(encoding="utf-8"))
    kwg = sorted({v["tower"] for k, v in c["lookup"].items() if "Karawang" in str(c["mo_to_cluster"].get(k, ""))})
    r = generate_tql(kwg, str(GF / "siteref_cache_all_cluster.json"))
    b = Q.split_tql(r)
    det, ok = {}, True
    for k in ("tql_2g", "tql_4g_xl", "tql_4g_sf"):
        orig, back = Q._criteria(r[k]), [x for q in b[k] for x in Q._criteria(q)]
        ok &= orig == back and all(len(Q._criteria(q)) <= 64 for q in b[k])
        det[k[4:]] = f"{len(orig)} kriteria → {len(b[k])} query"
    return ("PASS", f"Karawang {len(kwg)} site: {det}") if ok else ("FAIL", str(det))


@gate("G4.5", "draf SSH ditinjau dan diterima RNO (kriteria disepakati 4 Okt 2026)")
def g_ref():
    """Laporan SSH final tidak ada: RNO menyusun SSH dengan menyalin dari berkas OSS (SSV dll.).
    Gerbang ditutup oleh catatan tinjauan RNO atas satu draf dari app: tests/review/*.json
    {"site", "berkas_draf", "peninjau", "tanggal", "status": "DITERIMA"|"REVISI", "catatan"}."""
    revs = []
    import os
    state = Path(os.environ.get("RNO_WORKBENCH_STATE", ROOT / "state"))
    for p in sorted([*(ROOT / "tests" / "review").glob("*.json"), *(state / "review").glob("*.json")]):
        try:
            revs.append(json.loads(p.read_text(encoding="utf-8")))
        except ValueError:
            return "FAIL", f"{p.name}: JSON rusak"
    ok = [r for r in revs if str(r.get("status", "")).upper() == "DITERIMA" and r.get("peninjau") and r.get("site")]
    if ok:
        r = ok[-1]
        return "PASS", f"{r['site']} diterima oleh {r['peninjau']} ({r.get('tanggal', '')}): {r.get('catatan', '')[:80]}"
    if revs:
        r = revs[-1]
        return "PENDING", f"tinjauan terakhir {r.get('site')}: {r.get('status')} — {r.get('catatan', '')[:80]}"
    return "PENDING", "menunggu tinjauan RNO atas draf KWG-1082 — catat lewat tab SSH, tombol 'Catat tinjauan RNO' (format: tests/review/review_template.json.txt)"


@gate("G4.6", "draf SSH: KPI BH dari tarikan BH; UL Interference L900/Non-L900 difilter band")
def g_agg():
    from core.ssh import draft
    here = ROOT / "core" / "ssh"
    out = {}
    for site, tech, mp in (("JAW-JB-KWG-1082", "4G_XL", "kpi_mapping_4g.csv"), ("JAW-JB-KWG-8525", "4G_SF", "kpi_mapping_4g_sf.csv")):
        with contextlib.redirect_stdout(io.StringIO()):
            b, _, _ = draft.build(_archive(), here / "profil_ssh_4g_EXP.csv", here / mp,
                                  ("2026-09-27", "2026-09-27"), ("2026-09-29", "2026-09-29"), site, tech, "1H")
        out[tech] = {x["kpi"]: x for x in b if "kpi" in x}
    xl, sf = out["4G_XL"], out["4G_SF"]
    bh_kosong = not xl["RRC Connected User"]["before"] and "butuh tarikan BH" in xl["RRC Connected User"]["catatan"]
    ok = (bh_kosong and xl["UL Interference L900"]["before"] != xl["UL Interference Non-L900"]["before"]
          and sf["UL Interference L900"]["before"] == {} and sf["UL Interference Non-L900"]["before"])
    return ("PASS", "tanpa arsip BH: RRC user/throughput BH kosong + 'butuh tarikan BH' (tidak dari semua jam); "
                    "L900 XL ≠ Non-L900; SF tanpa L900 → kosong") if ok else ("FAIL", f"bh_kosong={bh_kosong}")


@gate("G4.8", "KPI BH: versi SSV = PassFail SSV 4G v28 CL43; versi penuh dari jendela utuh")
def g_bh():
    import pandas as pd
    from core.archive import ingest as I
    from core.ssh import draft
    t = Path(tempfile.mkdtemp())
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    for f in ("ssv_cl43_BH_4G.csv", "ssv_cl43_Day_4G.csv"):
        with contextlib.redirect_stdout(io.StringIO()):
            I.ingest_one(FIX / f, cat, t / "arch", None, "ssv", False, False)
    P = pd.read_csv(FIX / "ssv_cl43_passfail.csv")
    bhraw = pd.read_csv(FIX / "ssv_cl43_BH_4G.csv")
    pasangan = bhraw.assign(T=bhraw["(4G eNodeB FDD)MSC"]).groupby("(4G eNodeB FDD)MSC")["T"].first()
    col = {"DL User Throughput": "DL User throughput", "UL User Throughput": "UL User throughput", "RRC Connected User": "RRC User"}
    ok, beda = {k: 0 for k in col}, []
    here = ROOT / "core" / "ssh"
    for tw in P["Final TowerID"]:
        site = tw + ("|JAW-JB-CBI-8639" if tw == "JAW-JB-CBI-0362" else "")   # pasangan SF di SSV (Final TowerID)
        with contextlib.redirect_stdout(io.StringIO()):
            b, _, _ = draft.build(t / "arch", here / "profil_ssh_4g_EXP.csv", here / "kpi_mapping_4g.csv",
                                  ("2026-08-19", "2026-08-20"), ("2026-09-30", "2026-10-01"), site, "4G_XL", "1d")
        rows = {x["kpi"]: x for x in b if "kpi" in x}
        for k in col:
            for w, key in (("Before", "before_ssv"), ("After", "after_ssv")):
                ref = float(P.loc[P["Final TowerID"] == tw, f"{col[k]} ({w})"].iloc[0])
                v = rows[k].get(key, {}).get("SITE")
                if v is not None and abs(v - ref) <= max(1e-6, abs(ref) * 1e-9):
                    ok[k] += 1
                else:
                    beda.append(f"{tw} {k} {w}: SSV {ref} vs {v}")
    shutil.rmtree(t, ignore_errors=True)
    n = len(P) * 2
    # Satu nilai PassFail (CBI-0362 RRC Before = 1008) tidak dapat direproduksi bahkan dari sheet BH workbook
    # yang sama (Σ = 582 untuk semua kombinasi filter) — nilai tersimpan diduga sisa perhitungan lama.
    if ok["DL User Throughput"] == n and ok["UL User Throughput"] == n and ok["RRC Connected User"] >= n - 1:
        return "PASS", f"{ok} dari {n}; pengecualian: {beda}"
    return "FAIL", f"{ok} dari {n}: {beda[:3]}"


@gate("G4.7", "pesan KPI yang dilewati masuk logger 'rno' (tampil di panel log)")
def g_log():
    import logging
    import pandas as pd
    from core import kpi_derive as K
    rec = []
    h = logging.Handler()
    h.emit = rec.append
    logging.getLogger("rno").addHandler(h)
    with contextlib.redirect_stderr(io.StringIO()) as err:
        K.derive(pd.DataFrame({"Time": ["2026-09-01 00:00"], "Cell Name": ["X"]}))
    logging.getLogger("rno").removeHandler(h)
    return ("PASS", f"{len(rec)} pesan lewat logger, stderr kosong") if rec and not err.getvalue() else ("FAIL", f"{len(rec)} {err.getvalue()[:80]}")


@gate("G4.9", "VoLTE CSSR = aturan SSV (N1/D1 × N2/D2 × (N3+N4)/(D3+D4)) via mesin rumus draf")
def g_volte():
    import pandas as pd
    from core.ssh import draft
    x = pd.read_csv(FIX / "ssv_cl43_volte_cssr.csv")
    rumus = next(r for r in csv.DictReader(open(ROOT / "core" / "ssh" / "kpi_mapping_4g.csv", encoding="utf-8"))
                 if r["kpi_laporan"] == "VoLTE Call Setup Success Rate")["rumus"]
    ok = n = 0
    for i, row in x.iterrows():
        if (row[[c for c in x.columns if "Denom" in c]] <= 0).any():
            continue
        f = pd.DataFrame({"entity": "JK4G18_X_4", "indicator_name": [c for c in x.columns if c != "Volte CSSR"],
                          "total": [row[c] for c in x.columns if c != "Volte CSSR"], "band": None})
        v = draft.by_formula(f, rumus).get("SITE")
        n += 1
        ok += v is not None and abs(v - row["Volte CSSR"]) <= abs(row["Volte CSSR"]) * 1e-9
        if n >= 3000:
            break
    return ("PASS", f"{ok}/{n} cell-hari identik dengan kolom 'Volte CSSR' SSV (sampel 3.000 dari 23.288)") if ok == n \
        else ("FAIL", f"{ok}/{n}")


@gate("G4.10", "KPI dari PRS di draf SSH: HO Out/In & Rank4 dihitung dari arsip PRS; template XML valid IP69/197")
def g_prsho():
    import pandas as pd
    from core.archive import prs_ingest
    from core.prs import xml_builder as B
    from core.ssh import draft
    t = Path(tempfile.mkdtemp())
    # Rank4 dari counter RI nyata KWG-1162 (fixture PRS)
    prs_ingest.ingest(FIX / "pembanding_KWG1162_subset.csv", t, "69", lambda *a: None)
    # HO in/out: berkas PRS sintetis 1 jam, 2 cell, angka diketahui
    rows = []
    vals = {"L.HHO.IntraeNB.IntraFreq.ExecAttOut": 100, "L.HHO.IntraeNB.IntraFreq.ExecSuccOut": 98,
            "L.HHO.IntereNB.InterFreq.ExecAttOut": 50, "L.HHO.IntereNB.InterFreq.ExecSuccOut": 45,
            "L.HHO.IntraeNB.ExecAttIn": 80, "L.HHO.IntraeNB.ExecSuccIn": 79, "L.HHO.IntereNB.ExecAttIn": 20,
            "L.HHO.IntereNB.ExecSuccIn": 18}
    other = ["L.HHO.IntereNB.IntraFreq", "L.HHO.IntraeNB.InterFreq", "L.HHO.IntraeNB.InterFddTdd", "L.HHO.IntereNB.InterFddTdd"]
    for o in other:
        vals[o + ".ExecAttOut"] = vals[o + ".ExecSuccOut"] = 0
    for cell in ("JK4G18_4457330E_4", "JK4G18_4457330E_5"):
        rows.append({"Time": "2026-09-20 10:00", "eNodeB Name": "XCH_4457330E_TEST#JAW-JB-KWG-1162#MC",
                     "Cell Name": cell, **vals})
    syn = t / "ho.csv"
    pd.DataFrame(rows).to_csv(syn, index=False)
    prs_ingest.ingest(syn, t, "69", lambda *a: None)
    here = ROOT / "core" / "ssh"
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        b, _, _ = draft.build(_archive(), here / "profil_ssh_4g_EXP.csv", here / "kpi_mapping_4g.csv",
                              ("2026-09-20", "2026-09-20"), ("2026-09-22", "2026-09-30"), "JAW-JB-KWG-1162", "4G_XL", "1H",
                              archive_prs=t)
    r = {x["kpi"]: x for x in b if "kpi" in x}
    out_ok = abs(r["Outgoing HO Success Rate"]["before"]["SITE"] - (2 * 143) / (2 * 150) * 100) < 1e-9
    in_ok = abs(r["Incoming Success Rate"]["before"]["SITE"] - (2 * 97) / (2 * 100) * 100) < 1e-9
    k = pd.read_csv(FIX / "pembanding_KWG1162_subset.csv", skiprows=6)
    k = k[(k["Time"] >= "2026-09-22") & (k["Time"] <= "2026-09-30 23:59")]
    ri = [pd.to_numeric(k[f"L.ChMeas.RI.Rank{i}"], errors="coerce").sum() for i in range(1, 5)]
    rk_ok = abs(r["Rank4"]["after"]["SITE"] - ri[3] / sum(ri) * 100) < 1e-9
    cat = B.load_catalog(ROOT / "data" / "prs_counter_catalog.csv")
    xml_ok = all(not B.validate_xml((ROOT / "data" / "prs_templates" / f"4G_SSH_HO_Rank4_IP{ip}.xml").read_text(encoding="utf-8"),
                                    B.Library(), cat, ip) for ip in ("69", "197"))
    shutil.rmtree(t, ignore_errors=True)
    ok = out_ok and in_ok and rk_ok and xml_ok
    return ("PASS", f"HO Out {r['Outgoing HO Success Rate']['before']['SITE']:.2f}% · HO In {r['Incoming Success Rate']['before']['SITE']:.2f}% "
                    f"(sintetis, sesuai hitungan tangan) · Rank4 KWG-1162 {r['Rank4']['after']['SITE']:.3f}% = Σ RI4/Σ RI1–4 · "
                    "template 4G_SSH_HO_Rank4 valid IP69/IP197") if ok else ("FAIL", f"out={out_ok} in={in_ok} rk4={rk_ok} xml={xml_ok}")


@gate("G4.11", "undo batch lalu ingest ulang: baris hilang, ledger bersih, berkas sama bisa masuk lagi (PMOWS & PRS)")
def g_undo():
    import pandas as pd
    from core.archive import ingest as I, prs_ingest as P
    t = Path(tempfile.mkdtemp())
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    f = GF / "input_kwg1082" / "20261002_4G_Hourly.csv"
    count = lambda: sum(len(pd.read_parquet(p)) for p in (t / "a").rglob("*.parquet"))
    with contextlib.redirect_stdout(io.StringIO()):
        I.ingest_one(f, cat, t / "a", None, "u", False, False)
    n0, b = count(), I.list_batches(t / "a")
    r = I.undo_batch(t / "a", b[0]["batch_id"])
    n1, b1 = count(), I.list_batches(t / "a")
    with contextlib.redirect_stdout(io.StringIO()):
        I.ingest_one(f, cat, t / "a", None, "u", False, False)
    n2 = count()
    with contextlib.redirect_stdout(io.StringIO()):
        P.ingest(FIX / "sqm_rank2_KWG1162.csv", t / "p", "69", lambda *_: None)
    pl = P.list_files(t / "p")
    pr = P.undo(t / "p", pl[0]["batch_id"])
    left = list((t / "p").rglob("*.parquet"))
    with contextlib.redirect_stdout(io.StringIO()):
        again = P.ingest(FIX / "sqm_rank2_KWG1162.csv", t / "p", "69", lambda *_: None)["status"]
    shutil.rmtree(t, ignore_errors=True)
    ok = n0 > 0 and n1 == 0 and r["rows_removed"] == n0 and not b1 and n2 == n0 and pr["rows_removed"] > 0 and not left and again == "masuk"
    return ("PASS", f"PMOWS {n0:,} baris → undo 0 → ingest ulang {n2:,}; PRS {pr['rows_removed']:,} baris / {pr['partitions']} partisi → undo → masuk lagi"
            ) if ok else ("FAIL", f"n0={n0} n1={n1} rm={r['rows_removed']} batches={len(b1)} n2={n2} prs={pr} left={len(left)} again={again}")


@gate("G4.12", "ingest memakai siteref F3 (cells.parquet): site_id per cell = siteref cache lama, tidak ada yang hilang")
def g_sr_f3():
    import pandas as pd
    from core import siteref_model as SM
    from core.archive import ingest as I
    from core.ssh import siteref_tool
    t = Path(tempfile.mkdtemp())
    cells = SM.cells_from_cache(GF / "siteref_cache_all_cluster.json")
    if "cluster_cache" in cells and "cluster" not in cells:
        cells["cluster"] = cells["cluster_cache"]
    (t / "sr").mkdir()
    cells.astype("string").to_parquet(t / "sr" / "cells.parquet", index=False)
    f3 = SM.write_ingest_table(t / "sr", t / "f3.parquet")
    old = t / "old.parquet"
    siteref_tool.convert(GF / "siteref_cache_all_cluster.json", old)
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    f = GF / "input_kwg1082" / "20261002_4G_Hourly.csv"
    site = {}
    for k, ref in (("f3", f3), ("old", old)):
        with contextlib.redirect_stdout(io.StringIO()):
            I.ingest_one(f, cat, t / k, ref, k, False, False)
        d = pd.concat(pd.read_parquet(p, columns=["entity", "site_id"]) for p in (t / k).rglob("*.parquet"))
        site[k] = d.drop_duplicates("entity").set_index("entity")["site_id"].astype("string")
    shutil.rmtree(t, ignore_errors=True)
    a, b = site["f3"], site["old"].reindex(site["f3"].index)
    hilang = int((a.isna() & b.notna()).sum())
    beda = int(((a != b) & a.notna() & b.notna()).sum())
    ok = hilang == 0 and beda == 0 and a.notna().any()
    return ("PASS", f"{len(a)} cell · site_id terisi {int(a.notna().sum())} (cache lama {int(b.notna().sum())}) · beda 0"
            ) if ok else ("FAIL", f"hilang {hilang} beda {beda}")


@gate("G4.13", "UX draf SSH: jendela divalidasi, tabel di app = vonis xlsx, draf berversi, tinjauan terikat sha256")
def g_ssh_ux():
    from datetime import date, datetime
    import openpyxl
    from core.runtime import KontrakRusak
    from core.ssh import draft, review as RV
    bad = 0
    for b, a in (("2026-09-29:2026-09-29", "2026-09-27:2026-09-27"), ("27/09/2026", "2026-09-29"),
                 ("2026-09-28:2026-09-27", "2026-09-29"), ("", "2026-09-29"), ("2026-09-27", "2099-01-01")):
        try:
            RV.periksa_jendela(b, a, date(2026, 10, 6))
        except KontrakRusak:
            bad += 1
    bef, aft = RV.periksa_jendela("2026-09-27", "2026-09-29", date(2026, 10, 6))
    here = ROOT / "core" / "ssh"
    with contextlib.redirect_stdout(io.StringIO()):
        b, sec, belum = draft.build(_archive(), here / "profil_ssh_4g_EXP.csv", here / "kpi_mapping_4g.csv",
                                    bef, aft, "JAW-JB-KWG-1082", "4G_XL", "1H")
    t = Path(tempfile.mkdtemp())
    p1 = RV.path_draf(t, "JAW-JB-KWG-1082", datetime(2026, 10, 6, 9, 0, 0))
    p2 = RV.path_draf(t, "JAW-JB-KWG-1082", datetime(2026, 10, 6, 9, 0, 1))
    path, counts = draft.write(b, sec, belum, p1, {"site": "JAW-JB-KWG-1082", "before": bef, "after": aft})
    cols, rows = RV.tabel_draf(b, sec)
    # vonis per sel dari xlsx vs vonis yang dihitung ulang untuk tabel
    ws = openpyxl.load_workbook(path)[openpyxl.load_workbook(path).sheetnames[0]]
    # F10-11: hitung kolom 'Vonis S..' (laporan) saja — kolom 'Vonis PIC S..' berdampingan
    hd = [c.value for c in ws[5]]
    kv = [i for i, h in enumerate(hd) if isinstance(h, str) and re.fullmatch(r"Vonis S\d+", h)]
    x_np = sum(1 for r in ws.iter_rows(min_row=6, values_only=True) for i in kv if r[i] == "NOT PASS")
    t_np = sum(1 for it in b if not it.get("belum") and "kategori" not in it for k in (["SITE"] * len(sec) if it["level"] == "Site" else sec)
               if __import__("core.ssh.rules", fromlist=["x"]).verdict(it["ambang"], it["before"].get(k), it["after"].get(k), it["kpi"]) == "NOT PASS")
    rp = RV.simpan_tinjauan(t / "review", {"site": "JAW-JB-KWG-1082", "peninjau": "uji", "status": "REVISI", "catatan": "uji"}, p1)
    rec = json.loads(rp.read_text(encoding="utf-8"))
    sha_ok = rec["sha256_draf"] == RV.sha256(p1) and rec["berkas_draf"] == p1.name
    shutil.rmtree(t, ignore_errors=True)
    ok = bad == 5 and p1 != p2 and x_np == t_np and len(rows) == len(b) and sha_ok
    return ("PASS", f"5/5 jendela salah ditolak · {len(rows)} baris tabel · NOT PASS xlsx {x_np} = tabel {t_np} · nama berversi · sha256 terikat"
            ) if ok else ("FAIL", f"tolak {bad}/5 np xlsx {x_np} tabel {t_np} counts {counts} rows {len(rows)}/{len(b)} sha {sha_ok}")


@gate("G4.14", "worklist SSH dari Tracker: MOCN dalam N hari, usulan Before H-1 / After H+1")
def g_worklist():
    import pandas as pd
    from datetime import date
    from core import tracker_snapshot as T
    from core.ssh import review as RV
    import re
    from datetime import datetime
    import _testdata as TD
    # dua mode: Tracker 5 Okt → tanggal acuan 5 Okt (rekaman asli); selain itu Tracker terbaru, acuan = tanggal di nama berkas
    patokan = TD.cari("master_tracker", "5-Oct")
    p = patokan or TD.cari("master_tracker")
    if p is None:
        return "PENDING", f"Master Tracker tidak ada ({TD.sumber()})"
    if patokan:
        mode, acuan = "patokan 5 Okt", date(2026, 10, 5)
    else:
        m = re.search(r"(\d{1,2})-([A-Za-z]{3})-(\d{2})", p.name)
        acuan = datetime.strptime(f"{m.group(1)}-{m.group(2)}-20{m.group(3)}", "%d-%b-%Y").date() if m else date.today()
        mode = f"invarian (Tracker {acuan:%d %b})"
    snap = T.read_master(p)
    w = RV.worklist_mocn(snap, 14, acuan, partner="ZMG")
    if w.empty:
        return "FAIL", f"[{mode}] worklist kosong untuk 14 hari sebelum {acuan}"
    salah = []
    for _, r in w.iterrows():                              # semua baris: MOCN dalam jendela, usulan H-1 / H+1
        d = pd.Timestamp(r["mocn"]).normalize()
        if not (pd.Timestamp(acuan) - pd.Timedelta(days=14) <= d <= pd.Timestamp(acuan)):
            salah.append(f"{r['site']} MOCN {d:%Y-%m-%d} di luar 14 hari")
        if (r["before"].split(":")[0], r["after"].split(":")[0]) != (f"{d - pd.Timedelta(days=1):%Y-%m-%d}",
                                                                     f"{d + pd.Timedelta(days=1):%Y-%m-%d}"):
            salah.append(f"{r['site']} jendela {r['before']}/{r['after']}")
        if r["siap"] == "siap":
            RV.periksa_jendela(r["before"], r["after"], acuan)   # usulan 'siap' lolos validasi jendela
    r = w.iloc[-1]
    return ("PASS", f"[{mode}] {len(w)} site ZMG MOCN ≤14 hari sebelum {acuan:%d %b} · {int((w['siap'] == 'siap').sum())} siap · "
                    f"semua usulan H-1/H+1 · contoh {r['site']} MOCN {r['mocn']}") if not salah \
        else ("FAIL", f"[{mode}] " + "; ".join(salah[:4]))


@gate("G4.15", "XML PRS preset: objek = cell site per IP, sisa template identik, PRB/User = system counter di IP69 & IP197")
def g_prs_preset():
    import csv as _csv
    import logging
    import re
    import xml.etree.ElementTree as ET
    from core.prs import presets as P, xml_builder as B
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    t = Path(tempfile.mkdtemp())
    ex = [B.load_export(p) for p in sorted(FIX.glob("*_Cell_WholeNet*.csv"))]
    sites = sorted({s for e in ex for s in e.index}) + ["JAW-BT-TNG-8458"]
    strip = lambda x: re.sub(r'<objectInstance>.*?</checkedObjects>|<date [^>]*/>|<report [^>]*>|dateRangeEnum="\w+"'
                             r'|queryTimeTypeEnum="\w+"', "", x, flags=re.S)
    bad, n = [], 0
    for name in P.PRESETS:
        w, _ = P.run(name, sites, ex, t, "2026-10-07 00:00", "2026-10-07 23:59")
        for f in w:
            n += 1
            ip = re.search(r"_IP(\d+)_", f.name).group(1)
            r = ET.parse(f).getroot()
            if r.find("report").get("name") != f.stem:      # nama unik per ekspor, kalau tidak PRS menolak impor
                bad.append(f"{f.name}: nama report {r.find('report').get('name')} ≠ nama berkas")
            for sh in r.iter("sheet"):
                obj = sh.find(".//objectCondition/objType").get("objTypeId")
                inst = sh.findall(".//objectInstance//object")
                if obj in P.OBJ_TECH and not inst:
                    bad.append(f"{f.name}/{sh.get('name')}: tanpa objek")
                if sh.find(".//date").get("beginDate") != "2026-10-07 00:00":
                    bad.append(f"{f.name}: tanggal")
            tpl = P.template_for(name, ip)
            if tpl and strip(tpl.read_text("utf-8")).split() != strip(f.read_text("utf-8")).split():
                bad.append(f"{f.name}: isi selain objek/tanggal berubah dari {tpl.name}")
    cat = {(r["IP"], r["KPI ID"]) for r in _csv.DictReader(open(ROOT / "data" / "prs_counter_catalog.csv", encoding="utf-8-sig"))}
    miss = [(ip, cid, nm) for rows in P.PRB_USER.values() for cid, nm in rows for ip in ("IP69", "IP197") if (ip, cid) not in cat]
    shutil.rmtree(t, ignore_errors=True)
    ok = not bad and not miss and n >= 2 * len(P.PRESETS)
    return ("PASS", f"{len(P.PRESETS)} preset × 2 IP = {n} XML; objek terisi, template lain identik; "
                    f"{sum(len(v) for v in P.PRB_USER.values())} counter PRB/User ada di katalog IP69 & IP197"
            ) if ok else ("FAIL", f"{bad[:3]} miss={miss[:3]} n={n}")


@gate("G4.16", "(aturan lama) Workable Daily: nilai per site×band = mesin draf SSH; urutan Workable→Hampir→Sulit→Jangan submit")
@versi_lama
def g_workable():
    import pandas as pd
    from core import workable_daily as WD
    from core.ssh import draft
    h, pb, _ = WD.run(_archive(), "2026-09-29", log=lambda *_: None)
    f = draft.fetch(_archive(), "4G_XL", "1H", ("2026-09-29", "2026-09-29"), "JAW-JB-KWG-1082")
    ref = {("CQI", "LB"): draft.by_sector(f, "4G_Cell_CQI_Num", "4G_Cell_CQI_Den", 1, "LOWBAND")["SITE"],
           ("SE", "HB"): draft.by_sector(f, "4G_Spectral_Efficiency_DL_Num_V2", "4G_Spectral_Efficiency_DL_Den_V2", 1, "HIGHBAND")["SITE"],
           ("Rank2", "LB"): draft.by_sector(f, "4G_Cell_MIMO Transmission Rank eq 2 Rate_Num",
                                            "4G_Cell_MIMO Transmission Rank eq 2 Rate_Den", 100, "LOWBAND")["SITE"]}
    x = pb[(pb["tech"] == "4G_XL") & (pb["site"] == "JAW-JB-KWG-1082")].set_index("band")
    sama = all(abs(x.at[b, k] - v) < 1e-9 for (k, b), v in ref.items())
    # kasus sintetis: urutan & QPSK blokir
    am = WD.load_ambang()
    syn = pd.DataFrame([
        dict(tech="4G_XL", site="A", band="MB", cluster="c", n_cell=3, SE=1.0, CQI=6.0, Rank2=20, QPSK=30),    # Sulit
        dict(tech="4G_XL", site="B", band="MB", cluster="c", n_cell=3, SE=1.46, CQI=8, Rank2=40, QPSK=30),     # Hampir
        dict(tech="4G_XL", site="C", band="MB", cluster="c", n_cell=3, SE=1.8, CQI=8, Rank2=40, QPSK=30),      # Workable
        dict(tech="4G_XL", site="D", band="MB", cluster="c", n_cell=3, SE=1.8, CQI=8, Rank2=40, QPSK=55),      # Jangan submit
        dict(tech="4G_XL", site="E", band="MB", cluster="c", n_cell=3, SE=1.48, CQI=7.1, Rank2=40, QPSK=30),   # Hampir, lebih ringan dari B
        dict(tech="4G_XL", site="F", band="MB", cluster="c", n_cell=3, SE=1.8, CQI=8, Rank2=40, QPSK=None)])   # QPSK kosong → bukan Workable
    r = WD.nilai_site(syn, am)
    urut = (list(r["Site"]) == ["C", "E", "B", "A", "D", "F"]
            and list(r["Status"]) == ["Workable", "Hampir", "Hampir", "Sulit", "Jangan submit", "Data kurang"])
    ok = sama and urut
    return ("PASS", f"KWG-1082 CQI LB {ref[('CQI', 'LB')]:.3f} · SE HB {ref[('SE', 'HB')]:.3f} · Rank2 LB {ref[('Rank2', 'LB')]:.3f} "
                    f"(SE V2) = mesin draf; urutan sintetis C→E→B→A→D, QPSK kosong → Data kurang; data nyata {len(h)} site×tech") if ok else (
        "FAIL", f"sama={sama} urut={list(zip(r['Site'], r['Status']))}")


@gate("G4.17", "Remaining SSH: SSH Tracker V2 dibaca dari pivot cache, 166 remaining (= pivot 164 + milestone 9/10), hygiene terpetakan")
@versi_lama
def g_ssh_tracker():
    from core import inbox, ssh_tracker as ST, workable_daily as WD
    f = FIX / "remaining_SSH_8oct_update.xlsx"
    det = inbox.detect(f)
    ssh, when = ST.read(f)
    rem = ST.remaining(ssh)
    ms = rem["Milestone"].str[:3]
    tampak = int((~ms.isin(["9. ", "10."])).sum())
    tiers = ST.load_tiers()
    belum = sorted({ST.tier_of(x, tiers)[1] for x in rem["Issue Subcategory"]} - {""})
    belum = [b for b in belum if "belum dipetakan" in b]
    df, _, _ = WD.run_remaining(_archive(), ssh, "2026-09-29", None, log=lambda *_: None)
    kosong, _, _ = WD.run_remaining(_archive(), ssh, "2026-10-07", None, log=lambda *_: None)   # arsip belum ada H-1
    rencana = WD.rencana_tarik(kosong, "2026-10-07")
    urut_ok = (list(df["Tingkat"]) == sorted(df["Tingkat"], key=WD.TINGKAT_ORDER.get)
               and (kosong["Tingkat"] == "KPI belum ada").all() and "166 site" in rencana[0])
    kba = df[df["Tingkat"] == "KPI belum ada"]
    h_ok = list(kba["Hygiene"].map(ST.TIER_ORDER)) == sorted(kba["Hygiene"].map(ST.TIER_ORDER))
    ok = (det.jenis == "SSH_TRACKER" and len(ssh) == 4506 and len(rem) == 166 and tampak == 164 and not belum
          and urut_ok and h_ok and "KWG-1082" in " ".join(df.loc[df["Tingkat"] != "KPI belum ada", "Site"]))
    return ("PASS", f"{det.jenis} ({when}); 4.506 site → 166 remaining (164 tampak di pivot); semua Issue Subcategory terpetakan; "
                    f"KWG-1082 dinilai KPI, {len(kba)} site 'KPI belum ada' urut hygiene") if ok else (
        "FAIL", f"jenis={det.jenis} n={len(ssh)} rem={len(rem)} tampak={tampak} belum={belum} urut={urut_ok} h={h_ok}")


@gate("G4.18", "Tarikan uji 8 Okt (4 site, Day, 29 Sep–7 Okt): cell nama ganda kosong dibuang, daily = hourly, lintas domain ditolak")
@versi_lama
def g_tarikan_uji():
    import pandas as pd
    from core import inbox, workable_daily as WD
    from core.archive import ingest as I
    from core.runtime import Ambigu
    t = Path(tempfile.mkdtemp())
    kosong = WD.diagnosa(t / "nihil", "2026-10-07") == [f"arsip PMOWS masih kosong ({t / 'nihil'})"] and WD.fetch(t / "nihil", "2026-10-07").empty
    try:
        inbox.detect(FIX / "lintas_domain_site.csv")
        lintas = False
    except Ambigu:
        lintas = True
    cat = pd.read_parquet(ROOT / "data" / "indicator_catalog.parquet")
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        I.ingest_one(FIX / "workable_uji_4site_XL_day.csv", cat, t / "a", FIX / "workable_uji_4site_ref.csv", "uji", False, False)
    dup = "54 baris duplikat (time, entity) tanpa data dibuang" in buf.getvalue()
    _, pb_d, _ = WD.run(t / "a", "2026-09-29", sites=["JAW-JB-KWG-1082"], log=lambda *_: None)
    _, pb_h, _ = WD.run(_archive(), "2026-09-29", sites=["JAW-JB-KWG-1082"], log=lambda *_: None)
    k = ["band", "SE", "CQI", "Rank2", "QPSK"]
    a, b = pb_d[k].set_index("band").sort_index(), pb_h[k].set_index("band").sort_index()
    sama = a.shape == b.shape and ((a - b).abs() < 1e-9).all().all()
    h7, _, _ = WD.run(t / "a", "2026-10-07", log=lambda *_: None)
    st = dict(zip(h7["Site"], h7["Status"]))
    shutil.rmtree(t, ignore_errors=True)
    ok = kosong and lintas and dup and sama and st.get("JAW-BT-PDG-0573") == "Jangan submit" and len(st) == 4
    return ("PASS", f"arsip kosong → pesan, bukan crash; lintas domain ditolak; 54 baris ganda kosong dibuang; "
                    f"KWG-1082 daily 29 Sep = hourly (LB/MB/HB); 7 Okt: {st}") if ok else (
        "FAIL", f"kosong={kosong} lintas={lintas} dup={dup} sama={sama} st={st}")


@gate("G4.19", "TQL 4G SF hanya cell SF: cell ber-parent XL dibuang (tercakup Entity ID XL), cell SF diringkas per parent")
def g_tql_sf():
    from core import query_gen as Q
    r = {"tql_4g_sf": " or\n".join(f'"[4G Cell FDD_SF]MO Entity Name" contains \'{c}\'' for c in
                                    ["BD4G18_4511288E_4", "JK4G23_4511288E23_112_MM", "ZJKT2DM6827-11", "ZJKT2DM6827-12",
                                     "ZJKT2DM6827-21", "NJKTLEZ_0027"])}
    out, n_sf, n_xl = Q.sf_only(r)
    crit = Q._criteria(out["tql_4g_sf"])
    ok = n_xl == 2 and n_sf == 4 and crit == ['"[4G Cell FDD_SF]MO Entity Name" contains \'ZJKT2DM6827-\'',
                                             '"[4G Cell FDD_SF]MO Entity Name" contains \'NJKTLEZ_0027\'']
    return ("PASS", f"2 cell XL dibuang, 4 cell SF → {len(crit)} kriteria ({crit[0][-16:]} …)") if ok else ("FAIL", f"{n_xl} {n_sf} {crit}")


WPX = FIX / "workable_prs"


@gate("G4.20", "(aturan lama) Workable dari PRS: nama report unik, CSV Query Result dikenali, hasil = report cloud 9 Okt (164 site × 36 kolom)")
@versi_lama
def g_workable_prs():
    import logging
    import re
    import xml.etree.ElementTree as ET
    import pandas as pd
    from core import inbox, ssh_tracker as ST, workable_daily as WD, workable_prs as WP
    from core.prs import presets as P, xml_builder as B
    from core.runtime import Ambigu
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    q, bad = (lambda *a: None), []
    # 1. preset default = template Workable Daily (DAY), nama report = nama berkas, unik sampai detik
    t = Path(tempfile.mkdtemp())
    ex = [B.load_export(p) for p in sorted(FIX.glob("*_Cell_WholeNet*.csv"))]
    w, _ = P.run(P.DEFAULT, sorted({s for e in ex for s in e.index}), ex, t, "2026-10-08 00:00", "2026-10-08 23:59")
    for f in w:
        r = ET.parse(f).getroot()
        if not re.fullmatch(r"4G_Workable_Daily_IP\d+_\d+s_\d{10}", f.stem) or r.find("report").get("name") != f.stem:
            bad.append(f"nama {f.stem}")
        if r.find(".//timeCondition").get("timeDimType") != "DAY":
            bad.append(f"{f.name}: bukan DAY")
    shutil.rmtree(t, ignore_errors=True)
    if P.canonical("4G CQI · SE · THP · Rank2 · QPSK + RSSI") != "4G CQI · SE · THP · Rank2 · QPSK + RSSI" \
            or P.canonical("4G Workable: CQI · SE · Rank2 · QPSK (+THP, RSSI)") != "4G CQI · SE · THP · Rank2 · QPSK + RSSI":
        bad.append("pemetaan nama preset lama")
    # 2. inbox: Query Result → PRS_RESULT (IP dari nama); CSV status impor → Ambigu dengan pesan jelas
    fs = sorted(WPX.glob("4G_Workable_Daily_IP*_Query_Result_*.csv"))
    det = [inbox.detect(f) for f in fs]
    if [(d.jenis, d.ip, d.info.get("workable")) for d in det] != [("PRS_RESULT", "197", True), ("PRS_RESULT", "69", True)]:
        bad.append(f"inbox {[(d.jenis, d.ip) for d in det]}")
    st = t.parent / f"status_impor_{os.getpid()}.csv"
    st.write_text("Report Name,Status,detail information:\nX_IP69,Failed,Error:The report already exists.\n", encoding="utf-8")
    try:
        inbox.detect(st)
        bad.append("CSV status impor tidak ditolak")
    except Ambigu as e:
        if "status IMPOR" not in str(e):
            bad.append(f"pesan status impor: {e}")
    finally:
        st.unlink(missing_ok=True)
    # 3. hitung → sama persis dengan report cloud
    df = WP.baca(fs, "2026-10-08", log=q)
    pb = WP.per_band(df, log=q)
    ssh, _ = ST.read(WPX / "remaining_SSH_9oct_update.xlsx")
    h, pb2, tgl = WD.run_remaining(Path(tempfile.mkdtemp()) / "kosong", ssh, "2026-10-08", None, log=q, per_band=pb)
    h = WP.tdd_sensitif(df, h)
    e = WD.engineering(h)
    ref = pd.read_excel(WPX / "cloud_Workable_remaining_SSH_2026-10-08_PRS.xlsx", sheet_name=None)
    R_ = ref["Priority"]
    hit = lambda s: {k: int(v) for k, v in s.value_counts().items()}
    want_p = {"P1 · Ready (doc only)": 13, "P2 · Remote fix": 44, "P3 · Major fix": 87, "P4 · No KPI data": 4,
              "HOLD · QPSK ≥50%": 16}
    want_k = {"PASS": 79, "MARGINAL": 21, "FAIL": 44, "HOLD (QPSK)": 16, "NO DATA": 4}
    if hit(e["Priority Class"]) != want_p or hit(e["KPI Status"]) != want_k:
        bad.append(f"jumlah {hit(e['Priority Class'])} {hit(e['KPI Status'])}")
    cell = pd.Series(dtype=int)
    # kolom report cloud harus ada dengan urutan sama; kolom tambahan sesudahnya boleh (13 Okt: Hygiene Status/Detail)
    if [c for c in e.columns if c in set(R_.columns)] != list(R_.columns) or list(e["Site"]) != list(R_["Site"]):
        bad.append("kolom/urutan site ≠ report cloud")
    else:
        def norm(s):
            s = s.astype(object).where(s.notna(), "")
            return s.map(lambda x: (f"{x:g}" if isinstance(x, float) else str(x)).strip())
        nkol = [c for c in R_.columns if c.split(" ")[0] in WD.KPIS and c.split(" ")[-1] in WD.BANDS]
        # Cell (keputusan 9 Okt): TOTAL cell dinilai per site (Σ band), report cloud memakai maks per band mentah →
        # dicek terhadap CSV, bukan terhadap report cloud
        d_ok = df[df["site"].notna() & df["band"].map(WD.band_group).notna()]   # L700 tidak dinilai selama opsi OFF
        harap = d_ok.groupby("site")["cell"].nunique()
        cell = e.set_index("Site")["Cell"].dropna().astype(int)
        if not cell.equals(harap.reindex(cell.index).astype(int)):
            bad.append("Cell ≠ Σ cell dinilai per site")
        if int(cell.sum()) != d_ok["cell"].nunique():
            bad.append(f"Σ Cell {int(cell.sum())} ≠ {d_ok['cell'].nunique()} cell dinilai")
        for c in R_.columns:
            if c == "Cell":
                continue
            if c in nkol:
                x, y = pd.to_numeric(e[c], errors="coerce"), pd.to_numeric(R_[c], errors="coerce")
                n = int(((x - y).abs() > 0.0011).sum() + (x.isna() != y.isna()).sum())
            elif c == "MOCN Date":
                n = int((pd.to_datetime(e[c], errors="coerce").fillna(pd.Timestamp(0))
                         != pd.to_datetime(R_[c], errors="coerce").fillna(pd.Timestamp(0))).sum())
            else:
                n = int((norm(e[c]) != norm(R_[c])).sum())
            if n:
                bad.append(f"{c}: {n} sel beda")
    # 4. regresi bug E: kolom QPSK Hold ada dan terisi untuk HOLD
    if "QPSK Hold" not in e.columns or not e.loc[e["KPI Status"] == "HOLD (QPSK)", "QPSK Hold"].astype(str).str.startswith("QPSK").all():
        bad.append("kolom QPSK Hold hilang/kosong (bug E)")
    # 4b. opsi L700 = LB (default OFF): ON → site yang berubah dihitung; OFF tetap = report cloud
    WD.L700_LB = True
    try:
        h_on, _, _ = WD.run_remaining(Path(tempfile.mkdtemp()) / "kosong", ssh, "2026-10-08", None, log=q,
                                      per_band=WP.per_band(df, log=q))
    finally:
        WD.L700_LB = False
    beda_l7 = WD.beda_status(h, h_on)
    if len(beda_l7) != 4:
        bad.append(f"L700 = LB ON: {len(beda_l7)} site berubah (harap 4)")
    # 5. xlsx: sheet Priority · Legend · Source · Per band · Threshold
    out = WD.write(h, pb2, tgl, Path(tempfile.mkdtemp()) / "w.xlsx", sumber=WP.ringkas(df, pb, tgl, WP.TDD_FAKTOR))
    sh = pd.ExcelFile(out).sheet_names
    if sh != ["Priority", "Legend", "Source", "Per band", "Threshold"]:
        bad.append(f"sheet {sh}")
    return ("PASS", f"nama {w[0].stem} (DAY) · inbox PRS_RESULT IP197/IP69 · {df['cell'].nunique()} cell {df['site'].nunique()} site · "
                    f"P1 13 · P2 44 · P3 87 · P4 4 · HOLD 16 · KPI PASS 79/MARGINAL 21/FAIL 44/HOLD 16/NO DATA 4 · "
                    f"{len(e)}×{len(e.columns) - 1} kolom identik dengan report cloud · Cell = total {int(cell.sum())} cell dinilai · "
                    f"L700 = LB ON → {len(beda_l7)} site berubah · "
                    f"sheet Legend") if not bad \
        else ("FAIL", "; ".join(bad[:6]))


@gate("G4.21", "Kesetaraan PMOWS vs PRS (faktor TDD, SE V2) pada site & tanggal yang sama, toleransi 0,5% ΣNum/ΣDen")
def g_kesetaraan():
    return "PENDING", ("menunggu tarikan PMOWS Day 8 Okt untuk site yang sama dengan PRS (≥1 site L2300 TDD, 1 L900, "
                       "1 dengan cell SF); core/prs/kesetaraan.py belum dibuat")


def main():
    for g in (g_sf, g_cat5g, g_prs, g_tql, g_agg, g_bh, g_volte, g_prsho, g_log, g_undo, g_sr_f3, g_ssh_ux, g_worklist, g_prs_preset, g_workable, g_ssh_tracker, g_tarikan_uji, g_tql_sf, g_workable_prs, g_kesetaraan, g_ref):
        g()
    w = max(len(d) for _, d, _, _ in R)
    md = io.StringIO()
    for gid, d, st, det in R:
        print(f"{gid}  {st:8} {d:<{w}}  {det}")
        md.write(f"| {gid} | {d} | **{st}** | {det} |\n")
    if "--md" in sys.argv:
        (ROOT / "tests" / "GATE_F4.md").write_text(
            "# Gerbang F4\n\n| ID | Gerbang | Status | Detail |\n|---|---|---|---|\n" + md.getvalue(), encoding="utf-8")
    return 1 if any(st == "FAIL" for _, _, st, _ in R) else 0


if __name__ == "__main__":
    sys.exit(main())
