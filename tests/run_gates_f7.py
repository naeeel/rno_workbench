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
        "per band, reviewer + Avail (arsip kosong)": dict(per_band=True, profil="reviewer", avail=True)}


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
    sb = next(s for s in rev.index if rev.at[s, "Status"] == "Workable" and pd.notna(rev.at[s, "SE L2100"]))
    cells = df[df["site"].isin(["JAW-JB-KWG-1015", sb])][["ne", "cell", "local_cell", "mode", "band"]] \
        .drop_duplicates("cell")
    rows = []
    for d in ("2026-10-06", "2026-10-07", "2026-10-08"):
        for _, c in cells.iterrows():
            un = 0
            if f"#{sb}#" in c["ne"] and c["band"] == "2100" and d == "2026-10-07":
                un = round(86400 * 0.028)          # 97,2 % pada H-2
            rows.append([d, c["ne"], "CELL_" + c["mode"], c["cell"], c["local_cell"], "F", "100%", un])
    _prs_csv(t / "4G_KPI_Daily_IP69_Query_Result_20261009060000000(4G_KPI_Daily).csv", "4G_KPI_Daily_IP69",
             ["Date", "eNodeB Name", "Cell FDD TDD Indication", "Cell Name", "LocalCell Id", "eNodeB Function Name",
              "Integrity", "L.Cell.Unavail.Dur.Sys(s)"], rows)
    A.ingest_csv(next(t.glob("4G_KPI_Daily*.csv")), t / "kpi", log=q)
    avd = WD.avail_hari("2026-10-08", 3, kpi_root=t / "kpi")
    with WD.aturan(per_band=True, profil="reviewer", avail=True, hari=3):
        h, pb, _ = WD.run(Path("kosong"), "2026-10-08", per_band=WP.per_band(df, log=q), log=q, avail=avd)
        h = h.set_index("Site")
        hk, _, _ = WD.run(Path("kosong"), "2026-10-08", per_band=WP.per_band(df, log=q), log=q, avail=None)
        hk = hk.set_index("Site")
    k92 = h.loc[sb]
    if k92["Status"] != "Tidak stabil" or k92["Avail stable"] != "N" or "Avail L2100 97.2% H-2 (thr >=99%)" not in k92["Yang kurang"] \
            or abs(k92["Avail L2100 H-2"] - 97.2) > 0.01:
        bad.append(f"{sb} avail: {k92['Status']} {k92['Avail stable']} {str(k92['Yang kurang'])[-60:]}")
    if h.at["JAW-JB-KWG-1015", "Avail stable"] != "Y" or h.at["JAW-JB-CBI-8363", "Avail stable"] != "NO DATA":
        bad.append(f"avail Y/NO DATA: {h.at['JAW-JB-KWG-1015', 'Avail stable']} {h.at['JAW-JB-CBI-8363', 'Avail stable']}")
    lolos_kpi = set(rev.index[rev["Status"] == "Workable"])
    tanpa = hk.loc[sorted(lolos_kpi)]
    if (tanpa["Status"] == "Workable").any() or not (tanpa["Status"] == "Data kurang").all() \
            or not tanpa["Avail stable"].eq("NO DATA").all():
        bad.append("tanpa data availability: site lolos KPI harus NO DATA (bukan PASS)")
    for s in ("JAW-JB-KWG-1408", "JAW-JB-KWG-1114"):         # reject karena availability/NAV — arsip laptop belum punya
        if hk.at[s, "Avail stable"] != "NO DATA" or hk.at[s, "Status"] == "Workable":
            bad.append(f"{s}: avail {hk.at[s, 'Avail stable']}")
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
                    f"pembanding {n_beda} site beda; Avail: {sb} L2100 97,2% H-2 → HOLD (Avail), tanpa data → NO DATA "
                    f"(KWG-1408/1114 belum ada data); NAV PMOWS store = arsip lama; {ringkas}") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


def main():
    gates = [g_band]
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
