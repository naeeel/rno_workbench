#!/usr/bin/env python3
"""
tests/run_gates.py — gerbang fase RNO Workbench.

    python tests/run_gates.py            # semua gerbang F0
    python tests/run_gates.py --md       # tulis juga tests/GATE_F0.md

Status: PASS / FAIL / PENDING (butuh data yang belum ada; bukan kegagalan kode).
Keluar dengan kode 1 bila ada FAIL.
"""
from __future__ import annotations

import io
import logging
import re
import subprocess
import sys
import threading
import time
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIX = ROOT / "tests" / "fixtures"
sys.path.insert(0, str(ROOT))
logging.basicConfig(level=logging.WARNING, format="%(levelname)s %(message)s")

RESULTS: list[tuple[str, str, str, str]] = []


def gate(gid, desc):
    def deco(fn):
        def run():
            t0 = time.monotonic()
            try:
                status, detail = fn()
            except Exception as e:  # noqa: BLE001
                status, detail = "FAIL", f"{type(e).__name__}: {e}"
            RESULTS.append((gid, desc, status, f"{detail} ({time.monotonic() - t0:.1f}s)"))
        run.gid = gid
        return run
    return deco


# ── Gerbang resmi F0 (blueprint) ────────────────────────────────────────────
@gate("G0.1", "verify_registry lolos")
def g_registry():
    from core import schema
    probs = schema.verify_registry(strict=False)
    return ("PASS", f"{len(schema.FIELD_REGISTRY)} field, 0 masalah") if not probs else ("FAIL", "; ".join(probs))


@gate("G0.2", "katalog indikator 4 tech termuat")
def g_catalog():
    from core import catalog
    t = catalog.techs()
    miss = [x for x in catalog.EXPECTED_TECHS if x not in t]
    df = catalog.load()
    sample = df[df.tech == "4G_XL"].indicator_name.head(20).tolist() + ["Time", "MOEntity"]
    dt, why = catalog.detect_tech(sample)
    if dt != "4G_XL":
        return "FAIL", f"detect_tech salah: {dt} ({why})"
    import pandas as pd
    zs = sorted(FIX.glob("*5G*_mapping.zip"))
    resmi = df[df.model_type != "OBSERVED"].drop(columns="_norm")      # baris OBSERVED (F4) dari tarikan nyata
    rebuilt = catalog.add_zips(zs, resmi[resmi.tech != "5G"])
    if not rebuilt.reset_index(drop=True).equals(resmi.reset_index(drop=True)):
        return "FAIL", "add_zips dari fixture tidak menghasilkan katalog yang tersimpan"
    if miss == ["5G"]:
        return "PENDING", f"{t}; 5G belum ada — butuh zip mapping KPI_5G_DU_CELL / 5G_DUCell_Operator. detect_tech OK"
    return ("PASS", f"{t}; 5G dibangun ulang dari zip identik") if not miss else ("FAIL", f"tech hilang {miss}")


@gate("G0.3", "core tidak mengimpor tkinter")
def g_no_tk():
    mods = ["core.runtime", "core.schema", "core.catalog", "core.kpi_derive",
            "core.prs.xml_builder", "core.prs.counter_catalog", "core.prs.template_diff"]
    code = ("import sys; sys.modules['tkinter']=None; sys.path.insert(0, %r)\n" % str(ROOT) +
            "".join(f"import {m}\n" for m in mods) +
            "bad=[m for m in sys.modules if m.startswith('tkinter') and sys.modules[m] is not None]\n"
            "print('OK' if not bad else bad)")
    r = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True)
    out = (r.stdout + r.stderr).strip()
    return ("PASS", f"{len(mods)} modul core diimpor tanpa tkinter") if r.returncode == 0 and out.endswith("OK") \
        else ("FAIL", out[-400:])


# ── Gerbang tambahan: komponen yang dipindah dari sesi 30 Sep–2 Okt ─────────
@gate("G0.4", "runtime: progress, galat, pembatalan")
def g_runtime():
    from core.runtime import Progress, run_job, check_cancel, Dibatalkan, DataTidakAda
    seen = []
    p = Progress(total=5, label="uji")
    p.subscribe(lambda pr: seen.append(pr.done))
    assert run_job(lambda pr, c: [pr.step() for _ in range(5)] and 42, p).result(5) == 42 and seen == [1, 2, 3, 4, 5]
    ev = threading.Event()

    def slow(pr, c):
        for _ in range(200):
            check_cancel(c)
            time.sleep(0.01)
    j = run_job(slow, Progress(label="batal"), ev)
    time.sleep(0.05)
    j.cancel()
    try:
        j.result(5)
        return "FAIL", "pembatalan tidak berhenti"
    except Dibatalkan:
        pass
    try:
        run_job(lambda pr, c: (_ for _ in ()).throw(DataTidakAda("x"))).result(5)
        return "FAIL", "galat tidak diteruskan"
    except DataTidakAda:
        pass
    return "PASS", "progress 5/5, cancel → Dibatalkan, galat diteruskan ke pemanggil"


def _regen(path: Path):
    from core.prs import xml_builder as b
    r = ET.parse(path).getroot()
    rep = r.find("report")
    lib = b.load_library([path])
    sheets, orig = [], []
    for sh in r.iter("sheet"):
        tech = b.NE_TYPE_TO_TECH[sh.find("neTypeInfo").get("neTypeId")]
        if sh.find("./objectCondition/objType").get("objTypeId") == "CellSEqm":
            tech = "4G_SEQ"
        inst = sh.find(".//objectInstance/objType")
        oi = inst.get("objTypeId")
        objs = inst.findall(".//object")
        if oi.endswith("CellGrp"):
            o, cells = dict(mode="view", groups=[x.get(oi + "Name") for x in objs]), []
        elif oi == "PLMN":
            o, cells = dict(mode="empty"), []
        else:
            t = b.TECH[tech]
            o = dict(mode="cell")
            cells = [b.Cell("", x.get(t["ne_attr"]), x.get(t["cell_attr"]), None, "") for x in objs]
        tc, dr, d = sh.find(".//timeCondition"), sh.find(".//dateRange"), sh.find(".//date")
        o.update(grain=tc.get("timeDimType"), date_mode=dr.get("dateRangeEnum"),
                 begin=d.get("beginDate"), end=d.get("endDate"),
                 show=[(x.get("objectTypeId"), x.get("objectTypeName"), x.get("attrName"), x.get("colName"),
                        x.get("dataType"), x.get("isShowTable"), x.get("isShowGraph"))
                       for x in sh.findall(".//showAttr/attr")])
        kp = [b.Kpi(tech, c.get("name"), c.get("counterId"), c.get("type"), "x")
              for c in sh.findall("./counters/counter")]
        sheets.append((sh.get("name"), tech, kp, cells, o))
        orig.append(sh)
    g = ET.fromstring(b.build_xml(rep.get("name"), rep.get("desc"), sheets, lib, "", "",
                                  path=rep.get("path"), common_time=rep.get("commonTime") == "true"))
    diffs = []
    for a, c in zip(orig, g.iter("sheet")):
        for part in ("neTypeInfo", "counters", "timeCondition"):
            if [(e.tag, dict(e.attrib)) for e in a.find(part).iter()] != \
               [(e.tag, dict(e.attrib)) for e in c.find(part).iter()]:
                diffs.append(f"{a.get('name')}:{part}")
        oa = {tuple(sorted(x.attrib.items())) for x in a.findall(".//objectInstance//object")}
        oc = {tuple(sorted(x.attrib.items())) for x in c.findall(".//objectInstance//object")}
        if oa != oc:
            diffs.append(f"{a.get('name')}:objek")
    used = {c.get("counterId") for s in orig for c in s.findall("./counters/counter")}
    ua = {c.get("id"): dict(c.attrib) for k in (r.find("userCounters") or []) for c in k.findall("counter")}
    ug = {c.get("id"): dict(c.attrib) for k in g.find("userCounters") for c in k.findall("counter")}
    need = {k for k in ua if k in used}
    if any(ua[k] != ug.get(k) for k in need):
        diffs.append("userCounters")
    return len(orig), diffs


@gate("G0.5", "builder XML: template harian dibangun ulang identik")
def g_daily():
    files = sorted(FIX.glob("1790920542*.xml")) + [FIX / "5G_Nhael_ZMG_IP197.xml"]
    bad, n = [], 0
    for f in files:
        k, d = _regen(f)
        n += k
        if d:
            bad.append(f"{f.name}: {d}")
    return ("PASS", f"{len(files)} template, {n} sheet (view/empty/cell) identik") if not bad else ("FAIL", "; ".join(bad))


@gate("G0.6", "whole-network export asli: kolom terbaca, site → IP")
def g_wholenet():
    from core.prs import xml_builder as b
    exps = [b.load_export(p) for p in sorted(FIX.glob("*_Cell_WholeNet*.csv"))]
    cols = {(e.ip, e.tech): e.cols["cell"] for e in exps}
    per, rep = b.resolve_servers(exps, ["JAW-JK-CKG-0734", "JAW-JB-KWG-2089"], ["4G", "5G"])
    got = {(r["site"], r["tech"]): r["ip"] for r in rep if r["dipakai"]}
    exp = {("JAW-JK-CKG-0734", "4G"): "197", ("JAW-JK-CKG-0734", "5G"): "197",
           ("JAW-JB-KWG-2089", "4G"): "69", ("JAW-JB-KWG-2089", "5G"): "69"}
    if got != exp:
        return "FAIL", f"site→IP {got}"
    return "PASS", f"kolom cell {cols}; CKG-0734 (Jakarta Timur)→197, KWG-2089 (Karawang)→69"


@gate("G0.7", "KPI RNO: Rank2 & QPSK identik dengan kolom PRS")
def g_kpi():
    import pandas as pd
    from core import kpi_derive as K
    d = K.derive(K.read_prs_csv(FIX / "pembanding_KWG1162_subset.csv"))
    s = K.read_prs_csv(FIX / "sqm_rank2_KWG1162.csv")
    q = K.read_prs_csv(FIX / "qpsk_s_KWG1162.csv")
    m = d.merge(s, on=["Time", "Cell Name"]).merge(
        q[["Time", "Cell Name", "DL QPSK Ratio_s_Num", "DL QPSK Ratio_s_Den"]], on=["Time", "Cell Name"])
    for c in ["SQM_Rank2_Num_hyl", "SQM_Rank2_Den_hyl", "DL QPSK Ratio_s_Num", "DL QPSK Ratio_s_Den"]:
        m[c] = pd.to_numeric(m[c])
    v = m[m.SQM_Rank2_Den_hyl > 0]
    ok = {
        "rank2_num": (v["SQM_Rank2_hyl (%)_Num"] == v.SQM_Rank2_Num_hyl).all(),
        "rank2_den": (v["SQM_Rank2_hyl (%)_Den"] == v.SQM_Rank2_Den_hyl).all(),
        "qpsk_num": (v["DL QPSK Ratio_s (%)_Num"] == v["DL QPSK Ratio_s_Num"]).all(),
        "qpsk_den": (v["DL QPSK Ratio_s (%)_Den"] == v["DL QPSK Ratio_s_Den"]).all(),
    }
    return ("PASS", f"{len(v)} baris, Num & Den identik") if all(ok.values()) else ("FAIL", str(ok))


@gate("G0.8", "builder XML: batas 300 KPI ditegakkan")
def g_limit():
    from core.prs import xml_builder as b
    assert b.PRS_MAX_KPI == 300
    libs = [str(FIX / "4G_Pembanding_Rank2_QPSK_CQI_IP69.xml"), str(FIX / "5G_Nhael_ZMG_IP197.xml")]
    names = b.load_library(libs).names("4G")          # 269 + 82 = 351 KPI unik
    if len(names) <= 300:
        return "FAIL", f"fixture kurang: {len(names)} KPI"
    try:
        b.run_view(libs, {"4G": names}, ["Taishan01"], ROOT / "tests" / "_tmp", "T", "", "", with_siblings=False)
    except ValueError as e:
        if "300" not in str(e):
            return "FAIL", str(e)
        p = b.run_view(libs, {"4G": names[:300]}, ["Taishan01"], ROOT / "tests" / "_tmp", "T", "", "",
                       with_siblings=False)
        n = len(ET.parse(p).getroot().findall(".//counters/counter"))
        return ("PASS", f"{len(names)} KPI ditolak; 300 KPI lolos ({n} counter di XML)") if n == 300 \
            else ("FAIL", f"300 KPI menghasilkan {n} counter")
    return "FAIL", "lebih dari 300 KPI lolos"


def main():
    gates = [g_registry, g_catalog, g_no_tk, g_runtime, g_daily, g_wholenet, g_kpi, g_limit]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in RESULTS)
    out = io.StringIO()
    for gid, desc, st, det in RESULTS:
        line = f"{gid}  {st:8} {desc:<{w}}  {det}"
        print(line)
        out.write(f"| {gid} | {desc} | **{st}** | {det} |\n")
    if "--md" in sys.argv:
        (ROOT / "tests" / "GATE_F0.md").write_text(
            "# Gerbang F0\n\n| ID | Gerbang | Status | Detail |\n|---|---|---|---|\n" + out.getvalue(),
            encoding="utf-8")
    import shutil
    shutil.rmtree(ROOT / "tests" / "_tmp", ignore_errors=True)
    return 1 if any(st == "FAIL" for _, _, st, _ in RESULTS) else 0


if __name__ == "__main__":
    sys.exit(main())
