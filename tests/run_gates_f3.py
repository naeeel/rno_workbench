#!/usr/bin/env python3
"""
tests/run_gates_f3.py — gerbang F3: satu siteref + lapis Domain.

Gerbang blueprint: "siteref_check lolos di Karawang" dan "% ter-resolve tampil per batch".
Berkas besar diambil dari RNO_TEST_DATA (default /mnt/user-data/uploads); PENDING bila tidak ada.
"""
from __future__ import annotations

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
FIX = ROOT / "tests" / "fixtures"
GF = ROOT / "tests" / "golden_f1" / "data"
BIG = Path(os.environ.get("RNO_TEST_DATA", "/mnt/user-data/uploads"))
sys.path.insert(0, str(ROOT))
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


import _testdata as TD  # noqa: E402  — test_data_paths.json → RNO_TEST_DATA, pola toleran spasi
_JENIS = {"RAN_5G_*.xlsx": "ran5g", "*Hygiene_Report*.xlsx": "hygiene", "Rinjani_Internal_Clean_List.xlsx": "rinjani",
          "*Master_Tracker*.xlsx": "master_tracker", "*Mapping*Cell*Sector*.xlsb": "w36", "*W36*.xlsb": "w36"}


def big(p):
    return TD.cari(_JENIS[p])


@gate("G3.1", "siteref tunggal dibangun dari lapis cache + RAN 5G + Hygiene REF (+ Rinjani, Tracker)")
def g_build():
    import pandas as pd
    from core import siteref_model as SM, tracker_snapshot as T
    from core.prs.xml_builder import _rinjani_rows
    need = {k: big(v) for k, v in {"ran": "RAN_5G_*.xlsx", "hyg": "*Hygiene_Report*.xlsx",
                                    "rj": "Rinjani_Internal_Clean_List.xlsx", "tr": "*Master_Tracker*.xlsx"}.items()}
    miss = [k for k, v in need.items() if v is None]
    if miss:
        if need["tr"] is not None:                       # G3.4 / G3.9 cukup Tracker (+ RAN 5G), tidak butuh Hygiene
            CTX["tr"] = T.read_master(need["tr"])
        return "PENDING", f"berkas besar tidak ada: {miss} ({TD.sumber()})"
    layers = [SM.cells_from_cache(GF / "siteref_cache_all_cluster.json"), SM.cells_from_ran5g(need["ran"]),
              SM.cells_from_hygiene_ref(need["hyg"])]
    cells = SM.build_cells(*layers)
    tr = T.read_master(need["tr"])
    rj = pd.DataFrame(_rinjani_rows(need["rj"])[0])
    sites = SM.build_sites(cells, rj, tr)
    cells = SM.finalize(cells, sites)
    tmp = Path(tempfile.mkdtemp())
    pc, ps = SM.save(cells, sites, tmp)
    back = pd.read_parquet(pc)
    shutil.rmtree(tmp, ignore_errors=True)
    CTX.update(cells=cells, sites=sites, tr=tr)
    if len(back) != len(cells) or cells["cell"].duplicated().any():
        return "FAIL", "parquet tidak sama / cell ganda"
    tech = cells["tech"].value_counts().to_dict()
    return "PASS", (f"{len(cells):,} cell ({tech.get('4G', 0):,} 4G · {tech.get('5G', 0):,} 5G · {tech.get('2G', 0):,} 2G), "
                    f"{len(sites):,} tower; cells/sites.parquet tersimpan; asal per baris tercatat")


@gate("G3.2", "Resolver: sektor sama dengan dua fungsi lama (format disatukan)")
def g_sector():
    from core.legacy.engine_v19 import derive_sector
    from core.resolver import Resolver
    from core.ssh.rules import sector_of
    names = list(json.loads((GF / "siteref_cache_all_cluster.json").read_text(encoding="utf-8"))["lookup"])
    r = Resolver()
    bad = 0
    for n in names:
        a, b, c = sector_of(n), derive_sector(n), r.resolve(n).sector
        bb = re.sub(r"\D", "", str(b)) if b else ""
        if not (str(a or "") == bb == ("" if c is None else str(c))):
            bad += 1
    return ("PASS", f"{len(names):,}/{len(names):,} cell: rules.sector_of = derive_sector = Resolver") if bad == 0 \
        else ("FAIL", f"{bad} beda")


@gate("G3.3", "QC siteref (invarian siteref_check + Tracker) lolos di Karawang")
def g_qc():
    if "cells" not in CTX:
        return "PENDING", "butuh G3.1"
    from core import siteref_model as SM
    q = SM.qc(CTX["cells"], CTX["sites"], "Karawang", tracker=CTX["tr"])
    gagal = q[q.status == "GAGAL"]
    info = q[q.status == "INFO"]["cek"].tolist()
    return ("PASS", f"{int((q.status == 'LULUS').sum())} cek LULUS, 0 GAGAL; info: {info}") if gagal.empty \
        else ("FAIL", "; ".join(f"{a}: {b}" for a, b in gagal[["cek", "detail"]].values))


@gate("G3.4", "MocnEvent dari Tracker (Actual MOCN Date + Hour)")
def g_mocn():
    if "tr" not in CTX:
        return "PENDING", "butuh Master Tracker"
    from core import siteref_model as SM
    import pandas as pd
    tr = CTX["tr"]
    towers = ["JAW-JB-KWG-1082", "JAW-JB-KWG-1162", "JAW-JB-KWG-8525"]
    ev = {e.tower: e for e in SM.mocn_events(tr, towers)}
    lama = (str(ev["JAW-JB-KWG-1082"].waktu) if "JAW-JB-KWG-1082" in ev else "") == "2026-09-28 17:25:00" \
        and (str(ev["JAW-JB-KWG-1162"].waktu) if "JAW-JB-KWG-1162" in ev else "") == "2026-08-24 18:45:00"
    if TD.cari("master_tracker", "2-Oct"):               # patokan: Tracker 2 Okt — KWG-8525 masih NY Locked
        ok = lama and "JAW-JB-KWG-8525" not in ev
        return ("PASS", "[patokan 2 Okt] KWG-1082 28 Sep 17:25 · KWG-1162 24 Agu 18:45 · KWG-8525 (NY Locked) tanpa event") \
            if ok else ("FAIL", f"[patokan 2 Okt] {ev}")
    # invarian lintas versi: event ada ⇔ Actual MOCN Date terisi; tanggal & status = Tracker
    salah = []
    t = tr.drop_duplicates("Site ID Final").set_index("Site ID Final")
    for x in towers:
        r = t.loc[x]
        ada = pd.notna(pd.to_datetime(r["Actual MOCN Date"], errors="coerce"))
        if ada != (x in ev):
            salah.append(f"{x}: event {x in ev} vs tanggal {r['Actual MOCN Date']}")
        elif ada and (ev[x].status != r["MOCN Status"]
                      or ev[x].waktu.normalize() != pd.Timestamp(r["Actual MOCN Date"]).normalize()):
            salah.append(f"{x}: {ev[x]} vs {r['MOCN Status']} {r['Actual MOCN Date']}")
    if not lama:
        salah.append("MOCN historis KWG-1082 / KWG-1162 berubah")
    e8 = ev.get("JAW-JB-KWG-8525")
    return ("PASS", "[invarian] KWG-1082 28 Sep 17:25 · KWG-1162 24 Agu 18:45 · KWG-8525 "
                    + (f"{e8.status} {e8.waktu:%d %b %H:%M}" if e8 else "tanpa event") + " (sesuai Tracker)") if not salah \
        else ("FAIL", "[invarian] " + "; ".join(salah))


@gate("G3.5", "% ter-resolve per batch (PMOWS & PRS) lewat Resolver")
def g_rate():
    if "cells" not in CTX:
        return "PENDING", "butuh G3.1"
    import pandas as pd
    from core.kpi_derive import read_prs_csv
    from core.resolver import Resolver
    r = Resolver(CTX["cells"])
    out = {}
    for f in ("20261002_4G_Hourly.csv", "20261002_4G_Hourly_SF.csv"):
        out[f] = r.rate(pd.read_csv(GF / "input_kwg1082" / f, usecols=["MOEntity"])["MOEntity"])["persen"]
    out["PRS KWG-1162"] = r.rate(read_prs_csv(FIX / "sqm_rank2_KWG1162.csv")["Cell Name"])["persen"]
    out["5G CBI-8876/CKG-0073"] = r.rate(["JK5G23_5438737N23_531_MM", "JK5G26_5435087N26_563_MM"])["persen"]
    return ("PASS", str(out)) if all(v == 100.0 for v in out.values()) else ("FAIL", str(out))


@gate("G3.6", "W36 sebagai lapis utama")
def g_w36():
    p = big("*Mapping*Cell*Sector*.xlsb") or big("*W36*.xlsb")
    if not p:
        return "PENDING", "berkas W36 (.xlsb) belum ada di sesi ini; pembaca read_w36 siap, prioritasnya di atas cache"
    from core import siteref_model as SM
    w = SM.read_w36(p)
    return "PASS", f"{len(w):,} cell dari {p.name}"


@gate("G3.7", "UI: tab Siteref membangun & QC, tab Data menampilkan % ter-resolve")
def g_ui():
    if not (os.environ.get("DISPLAY") or sys.platform == "win32"):   # Windows tidak punya DISPLAY
        return "PENDING", "tidak ada display"
    need = [big("RAN_5G_*.xlsx"), big("*Master_Tracker*.xlsx")]
    if not all(need):
        return "PENDING", "berkas besar tidak ada"
    st = tempfile.mkdtemp()
    code = f"""
import sys, time; sys.path.insert(0, {str(ROOT)!r})
import ui.workbench as W
app = W.Workbench()
def pump(t=0.2):
    e = time.time() + t
    while time.time() < e: app.update(); time.sleep(0.02)
def wait(n):
    pump(0.3); t = time.time()
    while app.busy.get(n) and time.time() - t < 300: pump(0.2)
    pump(0.4)
app._tracker_load(W.Path({str(need[1])!r})); wait('tracker')
app.s.update(siteref_cache={str(GF / 'siteref_cache_all_cluster.json')!r}, ran5g={str(need[0])!r})
app._siteref_build(); wait('siteref'); wait('qc')
qc = [app.tv_qc.item(i)['values'][1] for i in app.tv_qc.get_children()]
from core import inbox
app._data_show(inbox.detect_many([{str(GF / 'input_kwg1082' / '20261002_4G_Hourly.csv')!r}, {str(FIX / 'sqm_rank2_KWG1162.csv')!r}]))
app._data_process(); wait('masuk')
rs = [app.tv_in.item(i)['values'][8] for i in app.tv_in.get_children()]
print('QC', ','.join(qc), '|', '|'.join(map(str, rs)))
app.destroy()
"""
    r = subprocess.run([sys.executable, "-W", "ignore", "-c", code], capture_output=True, text=True,
                       env={**os.environ, "RNO_WORKBENCH_STATE": st})
    shutil.rmtree(st, ignore_errors=True)
    out = next((l for l in r.stdout.splitlines() if l.startswith("QC")), "")
    ok = "GAGAL" not in out.split("|")[0] and out.count("100.0% (") == 2
    return ("PASS", out[:160]) if ok else ("FAIL", out or r.stderr[-400:])


@gate("G3.8", "RAN 5G: kolom Server dan tanggal snapshot disimpan per cell")
def g_server():
    p = big("RAN_5G_*.xlsx")
    if not p:
        return "PENDING", "RAN 5G tidak ada"
    from core import siteref_model as SM
    r = SM.cells_from_ran5g(p)
    ok = r["server"].notna().all() and r["snapshot"].nunique() == 1 and "server" in SM.CELL_COLS
    return ("PASS", f"server {r['server'].value_counts().head(3).to_dict()} · snapshot {r['snapshot'].iloc[0]}") if ok \
        else ("FAIL", "kolom server/snapshot kosong")


@gate("G3.9", "QC: W36 vs RAN 5G — W36 menang, selisih dilaporkan")
def g_lapis():
    p = big("RAN_5G_*.xlsx")
    if not p or "tr" not in CTX:
        return "PENDING", "butuh RAN 5G dan Master Tracker"
    import pandas as pd
    from core import siteref_model as SM
    r5 = SM.cells_from_ran5g(p)
    w = r5.iloc[10:].copy().assign(src="W36 › uji")            # W36 sintetis: 10 cell hilang,
    w.iloc[0, w.columns.get_loc("tower")] = "JAW-XX-XXX-0000"  # 1 tower beda, 2 cell tambahan
    w = pd.concat([w, w.iloc[[2, 3]].assign(cell=["X1", "X2"])])
    cells = SM.build_cells(w, r5)
    sites = SM.build_sites(cells, None, CTX["tr"])
    cells = SM.finalize(cells, sites)
    q = SM.qc(cells, sites, None, tracker=CTX["tr"], lapis={"W36": w, "RAN 5G": r5})
    det = q[q.cek.str.startswith("Cell 5G: W36")].iloc[0].detail
    menang = cells.set_index("cell").at[w.iloc[0]["cell"], "tower"] == "JAW-XX-XXX-0000"
    ok = menang and "hanya W36 2" in det and "hanya RAN 5G 10" in det and "tower beda 1" in det
    return ("PASS", f"W36 menang untuk tower; {det}") if ok else ("FAIL", f"menang={menang} {det}")


@gate("G3.10", "QC: MOCN date siteref lama vs Tracker dilaporkan (Tracker dipakai)")
def g_mocnqc():
    if "cells" not in CTX:
        return "PENDING", "butuh G3.1"
    from core import siteref_model as SM
    q = SM.qc(CTX["cells"], CTX["sites"], None, tracker=CTX["tr"])
    row = q[q.cek.str.startswith("MOCN date")]
    return ("PASS", row.iloc[0].detail[:120]) if len(row) else ("FAIL", "cek tidak ada")


@gate("G3.11", "Siteref cache dari berkas apa pun: JSON / zip / xlsx terbaca, berkas salah → pesan jelas (uji Windows 7 Okt)")
def g_cache_any():
    import json, zipfile
    import pandas as pd
    from core import siteref_cache as SC
    from core.legacy import engine_v19 as E
    from core.runtime import KontrakRusak
    G = ROOT / "tests" / "golden_f1" / "data" / "siteref_cache_all_cluster.json"
    t = Path(tempfile.mkdtemp())
    c = json.loads(G.read_text(encoding="utf-8"))
    with zipfile.ZipFile(t / "c.zip", "w") as z:
        z.write(G, "cache.json")
    rows = [{"Cellname": k, "Layer": v.get("band"), "TowerID": v.get("tower"), "New Cluster MOCN": c["mo_to_cluster"].get(k)}
            for k, v in list(c["lookup"].items())[:20000]]
    pd.DataFrame(rows).to_excel(t / "sr.xlsx", index=False)
    pd.DataFrame({"a": [1]}).to_excel(t / "lain.xlsx", index=False)
    sites = sorted({r["TowerID"] for r in rows if r["TowerID"]})[:30]
    hasil = {}
    for f in (G, t / "c.zip", t / "sr.xlsx"):
        r = E.generate_tql(sites, str(SC.ensure_json(f, t / "state")))
        hasil[f.suffix] = (len(r["sites_matched"]), r["tql_4g_xl"])
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Site Reference"
    hdr = [f"c{i}" for i in range(21)]
    hdr[1], hdr[2], hdr[7], hdr[10], hdr[20] = "MOEntity", "Tower Id", "Band", "Cluster", "MOCN Date Auto"
    ws.append(hdr)
    for r in rows:
        x = [None] * 21
        x[1], x[2], x[7], x[10] = r["Cellname"], r["TowerID"], r["Layer"], r["New Cluster MOCN"]
        ws.append(x)
    wb.save(t / "Site_Reference_Merged_Deduplicated.xlsx")
    r = E.generate_tql(sites, str(SC.ensure_json(t / "Site_Reference_Merged_Deduplicated.xlsx", t / "state")))
    hasil["SiteRef"] = (len(r["sites_matched"]), r["tql_4g_xl"])
    try:
        SC.load(t / "lain.xlsx")
        salah = False
    except KontrakRusak as e:
        salah = "lain.xlsx" in str(e)
    shutil.rmtree(t, ignore_errors=True)
    sama = len({v[1] for v in hasil.values()}) == 1 and all(v[0] == len(sites) for v in hasil.values())
    return ("PASS", f"{len(sites)} site → TQL identik dari .json/.zip/.xlsx/Site_Reference (mesin app_gui); xlsx bukan siteref → KontrakRusak bernama berkas"
            ) if sama and salah else ("FAIL", f"hasil {[(k, v[0]) for k, v in hasil.items()]} pesan_salah={salah}")


def main():
    for g in (g_build, g_sector, g_qc, g_mocn, g_rate, g_w36, g_ui, g_server, g_lapis, g_mocnqc, g_cache_any):
        g()
    w = max(len(d) for _, d, _, _ in R)
    md = io.StringIO()
    for gid, d, st, det in R:
        print(f"{gid}  {st:8} {d:<{w}}  {det}")
        md.write(f"| {gid} | {d} | **{st}** | {det} |\n")
    if "--md" in sys.argv:
        (ROOT / "tests" / "GATE_F3.md").write_text(
            "# Gerbang F3\n\n| ID | Gerbang | Status | Detail |\n|---|---|---|---|\n" + md.getvalue(), encoding="utf-8")
    return 1 if any(st == "FAIL" for _, _, st, _ in R) else 0


if __name__ == "__main__":
    sys.exit(main())
