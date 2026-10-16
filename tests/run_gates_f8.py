#!/usr/bin/env python3
"""tests/run_gates_f8.py — gerbang F8: template PRS by NE (bukan custom view OSS), ZMG_Harian (pagi) + Workable (sore),
ekspor PRS zip-CSV / xlsx per sub-report, Average TA, hygiene mentah sesuai grain tarikan, proyeksi tugas nyata."""
from __future__ import annotations

import contextlib
import io
import os
import re
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FX = ROOT / "tests" / "fixtures"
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
                import traceback
                st, det = "FAIL", f"{type(e).__name__}: {e} @ {traceback.extract_tb(e.__traceback__)[-1].lineno}"
            R.append((gid, desc, st, f"{det} ({time.monotonic() - t0:.1f}s)"))
        return run
    return deco


@gate("G8.1", "Template terjadwal by NE (BYLEVEL, objek kosong → pilih semua NE), BUKAN custom view OSS; prs_view_groups dihapus")
def g_byne():
    import logging
    from core.prs import scheduled as S
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    bad = []
    t = Path(tempfile.mkdtemp())
    with contextlib.redirect_stdout(io.StringIO()):
        ps = S.tulis_semua(t)
    for p in ps:
        x = p.read_text(encoding="utf-8")
        blok = re.findall(r"<objectViewType.*?</checkedObjects>", x, re.S)
        if "BYVIEW" in x or "sView_OSS" in x or not blok or any('viewType="BYLEVEL"' not in b or "<object " in b for b in blok):
            bad.append(p.name)
    contoh = (S.OUT / "ZMG_Harian_IP69.xml").read_text(encoding="utf-8").replace(
        '<objectViewType viewType="BYLEVEL" viewName="0"/>', '<objectViewType viewType="BYVIEW" viewName="OSS"/>', 1)
    if not any("custom view" in m for m in S.periksa(contoh)):
        bad.append("periksa tidak menolak custom view")
    if (ROOT / "data" / "prs_view_groups.json").exists() or hasattr(S, "view_groups"):
        bad.append("prs_view_groups.json / view_groups masih ada")
    disk = sorted((S.OUT).glob("*.xml"))
    if any("BYVIEW" in f.read_text(encoding="utf-8") for f in disk):
        bad.append("data/prs_templates/terjadwal masih memuat BYVIEW")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"{len(ps)} XML dibangkitkan + {len(disk)} di data/prs_templates/terjadwal: semua BYLEVEL tanpa objek "
                    "tetap; periksa menolak custom view OSS; prs_view_groups.json tidak ada") if not bad else ("FAIL", "; ".join(bad[:5]))


@gate("G8.2", "Template harian utama: ZMG_Harian IP69/IP197 (5 sub-report, by NE, Yesterday, system counter) = struktur template asli; Workable sore")
def g_harian():
    import logging
    from core.prs import scheduled as S
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    bad = []
    for ip in ("69", "197"):
        x = (S.OUT / f"ZMG_Harian_IP{ip}.xml").read_text(encoding="utf-8")
        m = S.periksa_harian(x, ip)
        sh = S._sheets(x)
        if m or [(s["nama"], s["grain"], len(s["sys"])) for s in sh] != [
                ("4G_TA", "DAY", 12), ("4G_ASM", "DAY", 8), ("4G_RSSI", "DAY", 3), ("5G_TA", "DAY", 16), ("5G_RSSI", "HOUR", 1)] \
                or "WEB_YESTERDAY" not in x or "USER_COUNTER" in x:
            bad.append(f"IP{ip}: {m or [(s['nama'], s['grain'], len(s['sys'])) for s in sh]}")
    # struktur yang salah harus terdeteksi
    rusak = (S.OUT / "ZMG_Harian_IP69.xml").read_text(encoding="utf-8").replace('colName="Sector equipment ID"', 'colName="X"', 1)
    if not any("4G_ASM" in m for m in S.periksa_harian(rusak, "69")):
        bad.append("perubahan kolom sub-report tidak terdeteksi")
    t = Path(tempfile.mkdtemp())
    ps = S.tulis_harian(t)
    if sorted(p.name for p in ps) != ["4G_Workable_Daily_IP197.xml", "4G_Workable_Daily_IP69.xml",
                                      "ZMG_Harian_IP197.xml", "ZMG_Harian_IP69.xml"]:
        bad.append(f"tulis_harian: {[p.name for p in ps]}")
    w = (t / "4G_Workable_Daily_IP69.xml").read_text(encoding="utf-8")
    if "L.Cell.Unavail.Dur.Sys" not in w or S.periksa(w):
        bad.append("Workable sore tanpa availability / tidak lolos syarat terjadwal")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "SC.tulis_semua() if terpisah else SC.tulis_harian()" not in ui:
        bad.append("tombol Template terjadwal tidak memakai tulis_harian")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", "ZMG_Harian IP69 & IP197: 4G_TA DAY 12 · 4G_ASM DAY 8 (CellSEqm) · 4G_RSSI DAY 3 · 5G_TA DAY 16 · 5G_RSSI "
                    "HOUR 1, by NE, Yesterday, tanpa user counter, validate_xml bersih, struktur = 4G_TA/4G_ASM_RSSI/"
                    "5G_RSSI_ZMG asli; tombol 'Template terjadwal' = ZMG_Harian + 4G_Workable_Daily (terpisah lama = opsi)") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G8.3", "Ekspor PRS ZMG_Harian: zip-CSV & xlsx (sheet per sub-report) dikenali, dirute per sub-report, IP dari nama, hasil sama")
def g_ekspor():
    import duckdb
    from core import arsip_kpi as A, inbox
    bad = []
    F8, F7 = FX / "f8", FX / "f7"
    harap = [("4G_TA", "4G", "1d"), ("4G_ASM", "4G_SEQ", "1d"), ("4G_RSSI", "4G", "1d"), ("5G_TA", "5G", "1d"), ("5G_RSSI", "5G", "1h")]
    nilai = {}
    t = Path(tempfile.mkdtemp())
    for f in sorted(F8.glob("ZMG_Harian_IP69_Query_Result_*")):
        d = inbox.detect(f)
        if d.jenis != "PRS_RESULT" or d.ip != "69" or d.info.get("sub") != [h[0] for h in harap]:
            bad.append(f"deteksi {f.suffix}: {d.jenis} IP{d.ip} {d.info.get('sub')}")
        root = t / f.suffix[1:]
        r = A.ingest(f, root, log=q)
        if [(x["sheet"], x["tech"], x["grain"]) for x in r] != harap or {x["ip"] for x in r} != {"69"} \
                or any(x.get("catatan") for x in r):
            bad.append(f"ingest {f.suffix}: {[(x['sheet'], x['tech'], x['grain'], x['ip'], x.get('catatan')) for x in r]}")
        con = duckdb.connect()
        v = {}
        for tech, grain in {(h[1], h[2]) for h in harap}:
            cnt = A.view(con, root, tech, grain, "v", "PRS")
            v[(tech, grain)] = con.execute(f"SELECT * EXCLUDE (date) FROM v ORDER BY ne, local_cell, waktu").df() \
                .drop(columns=[c for c in ("batch", "report") if c in cnt], errors="ignore")
            if (tech, grain) == ("4G", "1d"):
                n, nta, nrs = con.execute('SELECT COUNT(*), COUNT("L.RA.TA.UE.Index0"), COUNT("L.UL.Interference.Avg") FROM v').fetchone()
                if not n or nta != n or nrs != n:
                    bad.append(f"{f.suffix}: 4G_TA & 4G_RSSI saling menimpa ({n} baris, TA {nta}, RSSI {nrs})")
            if (tech, grain) == ("4G_SEQ", "1d"):
                if con.execute("SELECT COUNT(*) FROM v WHERE ne LIKE '%SUM-LA-LIW-0020%'").fetchone()[0] < 2:
                    bad.append("kunci ASM (eNodeB pindah ID) hilang")
        con.close()
        nilai[f.suffix] = v
    for k in nilai.get(".zip", {}):
        a, b = nilai[".zip"][k], nilai[".xlsx"][k]
        kol = [c for c in a.columns if c in b.columns and c not in ("batch", "integrity")]
        if len(a) != len(b) or not a[kol].reset_index(drop=True).astype(str).equals(b[kol].reset_index(drop=True).astype(str)):
            bad.append(f"{k}: zip ≠ xlsx")
    lama = {f.name: inbox.detect(f).jenis for f in F7.glob("*.csv")}
    if set(lama.values()) - {"PRS_RESULT", "PRS_QUERY"}:
        bad.append(f"template lama tidak dikenali: {lama}")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if '(".csv", ".zip", ".xlsx")' not in ui or "A.xlsx_prs(f)" not in ui:
        bad.append("inbox UI tidak menerima .xlsx")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", "zip (CSV per sub-report) & xlsx (sheet per sub-report, Integrity numerik dikonversi) → 4G_TA/4G_RSSI arsip 4G "
                    "1d (keduanya utuh per cell — kunci baris kini memuat sub-report), 4G_ASM → 4G_SEQ (kunci + eNodeB ID), 5G_TA "
                    "→ 5G 1d, 5G_RSSI → 5G 1h; IP69 dari nama report, tanpa 'menggantikan batch'; isi zip = xlsx; template lama "
                    "tetap dikenali") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G8.4", "Average TA: 4G bobot titik tengah bin LTE (Index0–11), 5G bobot NR_Average TA (Index0–12; 13–15 apa adanya); "
              "F10-5: dihitung mesin tunggal core/kpi_trend; Source mencatat")
def g_ta():
    import csv as _csv
    import numpy as np
    import pandas as pd
    from openpyxl import load_workbook
    from core import arsip_kpi as A, hygiene_mentah as HM, kpi_trend as K
    bad = []
    b4 = [78, 195, 390, 780, 1482, 2730, 5070, 10530, 22230, 41730, 65130, 76830]
    b5 = [19.5, 78, 195, 390, 741, 1365, 2535, 5265, 11115, 22815, 44265, 79365, 100815]
    for lo, b in ((K.KT.TA4_LO, b4), (K.KT.TA5_LO, b5)):      # bobot 'tengah' kpi_trend = titik tengah bin yang sama
        lo = np.array(lo, dtype=float)
        if list((lo + np.append(lo[1:], lo[-1])) / 2) != b:
            bad.append("bobot TA kpi_trend")
    if hasattr(HM, "rata_ta") or hasattr(HM, "TA4_BOBOT"):
        bad.append("rumus TA duplikat masih ada di hygiene_mentah")
    cfg = K.Cfg()
    d = pd.DataFrame({f"L.RA.TA.UE.Index{i}": [3 if i == 0 else (1 if i == 11 else 0)] for i in range(12)})
    if abs(K.ta_metrics(d, "4G", cfg)["Avg TA (m)"].iloc[0] - (3 * 78 + 76830) / 4) > 1e-6:
        bad.append("ta_metrics 4G")
    e = pd.DataFrame({f"N.RA.TA.UE.Index{i}": [1 if i in (1, 15) else 0] for i in range(16)})
    if K.ta_metrics(e, "5G", cfg)["Avg TA (m)"].iloc[0] != 78:
        bad.append("5G: Index15 ikut dirata-rata")
    t = Path(tempfile.mkdtemp())
    A.ingest(next((FX / "f8").glob("ZMG_Harian_IP69_*.zip")), t / "kpi", log=q)
    sites = {}
    for f in (FX / "f7").glob("*(RSSI).csv"):
        for l in f.read_text(encoding="utf-8-sig").splitlines():
            m = re.search(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})#", l)
            if m:
                sites[m.group(1)] = "X"
    for l in (FX / "f7" / "RSSI_20261014_081953_5G.csv").read_text(encoding="utf-8-sig").splitlines()[1:]:
        m = re.search(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})#", l)
        if m:
            sites[m.group(1)] = "X"
    fs, _ = HM.ekspor(t / "kpi", "2026-10-13", "2026-10-13", sites, t / "o", log=q)
    wb = load_workbook(fs[0], read_only=True)

    def lembar(nm):
        r = list(wb[nm].values)
        return pd.DataFrame(r[1:], columns=r[0])
    t4, t5 = lembar("4G_TA"), lembar("5G_TA")
    src = {r[0]: r[1] for r in wb["Source"].values}
    wb.close()
    for df, pre, tech in ((t4, "L.RA.TA.UE.Index", "4G"), (t5, "N.RA.TA.UE.Index", "5G")):
        kol = [c for c in df.columns if str(c).startswith(pre)]
        harap = K.ta_metrics(df[kol].apply(pd.to_numeric, errors="coerce"), tech, cfg)["Avg TA (m)"]
        if "Avg TA (m)" not in df or df["Avg TA (m)"].isna().all()                 or not np.allclose(df["Avg TA (m)"].astype(float), harap.astype(float), equal_nan=True):
            bad.append(f"kolom Avg TA {pre}")
    if "N.RA.TA.UE.Index15" not in t5 or "Mesin hitung" not in src or "Index13–15" not in src.get("TA", ""):
        bad.append("Source / kolom mentah Index13–15")
    km = {r["kpi_pmows"]: r for r in _csv.DictReader(open(ROOT / "data" / "kpi_map_pmows_prs.csv", encoding="utf-8-sig"))}
    ex = km["Average TA (benar)"]["num_expr"]
    if not ex.startswith("78*L.RA.TA.UE.Index0") or "76830*L.RA.TA.UE.Index11" not in ex \
            or "156*L.RA.TA.UE.Index0" not in km["Average TA (meniru server)"]["num_expr"]:
        bad.append("kpi_map Average TA (benar)")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"4G_TA {len(t4)} baris & 5G_TA {len(t5)} baris: kolom 'Avg TA (m)' dari mesin tunggal kpi_trend (bobot titik "
                    "tengah bin = 78…76830 m / NR 19,5…100815 m); 5G Index13–15 tampil apa adanya (tidak dirata-rata); Source "
                    "mencatat mesin hitung; "
                    "Request 'Average TA (benar)' memakai bobot titik tengah bin LTE Index0–11 (versi server tetap pembanding)") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G8.5", "Hygiene mentah sesuai grain tarikan: 4G_ASM/4G_RSSI harian, 5G_RSSI per jam, tanpa label/kolom BH (logika BH ada, tidak aktif)")
def g_mentah():
    import pandas as pd
    from openpyxl import load_workbook
    from core import arsip_kpi as A, hygiene_mentah as HM
    bad = []
    if HM.BH_AKTIF or list(HM.lembar()) != ["4G_TA", "4G_ASM", "4G_RSSI", "5G_TA", "5G_RSSI"] or not HM.SHEETS_BH:
        bad.append(f"definisi sheet: {list(HM.lembar())}")
    t = Path(tempfile.mkdtemp())
    A.ingest(next((FX / "f8").glob("ZMG_Harian_IP69_*.xlsx")), t / "kpi", log=q)
    sites = {}
    for f in (FX / "f7").glob("*.csv"):
        for l in f.read_text(encoding="utf-8-sig").splitlines():
            m = re.search(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})#", l)
            if m:
                sites[m.group(1)] = "X"
    fs, _ = HM.ekspor(t / "kpi", "2026-10-13", "2026-10-13", sites, t / "o", log=q)
    wb = load_workbook(fs[0], read_only=True)
    nama = wb.sheetnames

    def lembar(nm):
        r = list(wb[nm].values)
        return pd.DataFrame(r[1:], columns=r[0])
    d = {nm: lembar(nm) for nm in ("4G_ASM", "4G_RSSI", "5G_RSSI")}
    src = {r[0]: r[1] for r in wb["Source"].values}
    wb.close()
    if nama[:5] != ["4G_TA", "4G_ASM", "4G_RSSI", "5G_TA", "5G_RSSI"] or any("BH" in n for n in nama):
        bad.append(f"sheet {nama}")
    if any("bh_driver" in x.columns for x in d.values()) or "Date" not in d["4G_ASM"] or "Date" not in d["4G_RSSI"] \
            or "Start Time" not in d["5G_RSSI"]:
        bad.append("kolom grain / bh_driver")
    jam = d["5G_RSSI"].groupby("Cell Name")["Start Time"].nunique()
    if jam.empty or (jam != 24).any() or "TIDAK aktif" not in str(src.get("BH")):
        bad.append(f"5G_RSSI per jam {jam.to_dict()} / Source BH {src.get('BH')}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"sheet {', '.join(nama[:5])}: 4G_ASM {len(d['4G_ASM'])} & 4G_RSSI {len(d['4G_RSSI'])} baris harian, 5G_RSSI "
                    f"{len(d['5G_RSSI'])} baris = 24 jam per cell; tanpa bh_driver; Source 'BH TIDAK aktif'; logika BH tetap ada "
                    "(SHEETS_BH, diuji G6.4 dengan BH_AKTIF)") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G8.6", "Proyeksi disk dari tugas nyata (ZMG_Harian pagi + 4G_Workable_Daily sore + template lain yang dijadwalkan)")
def g_proyeksi():
    from core import arsip_kpi as A
    from core.prs import scheduled as S
    bad = []
    tg, ket = S.tugas_terjadwal()
    harap = {("4G", "1d"): 12 + 3 + 29, ("4G_SEQ", "1d"): 8, ("5G", "1d"): 16, ("5G", "1h"): 1}
    if tg != harap:
        bad.append(f"counter tugas {tg}")
    tg2, _ = S.tugas_terjadwal(["4G_KPI_Hourly_Core"])
    if tg2.get(("4G", "1h")) != 31:
        bad.append("template lain yang dijadwalkan tidak ikut")
    t = Path(tempfile.mkdtemp())
    wn = t / "wn"
    wn.mkdir()
    for f in FX.glob("*_Cell_WholeNet*.csv"):
        shutil.copy(f, wn / f.name)
    pj = A.proyeksi(t / "kpi", 30, 90, wn, tugas=tg)
    kunci = {k for k, v in pj.items() if v.get("tugas")}
    l4, l5 = A.hitung_lte(wn), A.hitung_nr(wn)
    if kunci != set(harap) or ("4G", "1h") in kunci or pj[("4G", "1d")]["counter"] != 44 \
            or pj[("4G", "1d")]["lingkup"] != l4["cell"] or pj[("5G", "1h")]["lingkup"] != l5["cell"]:
        bad.append(f"proyeksi: {sorted(kunci)} {pj.get(('4G', '1d'))}")
    k1 = A.ketahanan_disk(t / "kpi", pj=pj)
    if not k1["n_sumber"] or k1["kebutuhan"] <= 0:
        bad.append("ketahanan disk tidak memakai tugas terjadwal (belum diarsip)")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"tugas: 4G harian 44 counter (ZMG 4G_TA 12 + 4G_RSSI 3 + Workable 29), 4G_SEQ harian 8, 5G harian 16, 5G per "
                    f"jam 1; objek dari whole-network (LTE {l4['cell']:,} / NR {l5['cell']:,} cell di fixture); template tidak "
                    "terjadwal (4G_KPI_Hourly_Core, ASM per jam, …) tidak dihitung kecuali didaftarkan") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_byne, g_harian, g_ekspor, g_ta, g_mentah, g_proyeksi]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
