#!/usr/bin/env python3
"""
tests/run_gates_f2.py — gerbang F2 (satu jendela).

Gerbang resmi blueprint F2: "satu hari kerja penuh tanpa membuka app lama" — itu
diverifikasi pemakai. Di sini diuji semua bagian yang bisa diuji otomatis.
Berkas besar (Master Tracker 34 MB, Hygiene 49 MB, Rinjani 18 MB) tidak dibundel;
gerbangnya PENDING bila tidak ada di RNO_TEST_DATA (default /mnt/user-data/uploads).
"""
from __future__ import annotations

import io
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIX = ROOT / "tests" / "fixtures"
BIG = Path(os.environ.get("RNO_TEST_DATA", "/mnt/user-data/uploads"))
sys.path.insert(0, str(ROOT))
R = []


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


import _testdata as TD  # noqa: E402  — test_data_paths.json → RNO_TEST_DATA


@gate("G2.1", "Masuk: jenis berkas dari isi (bukan nama)")
def g_inbox():
    from core import inbox
    exp = {"pembanding_KWG1162_subset.csv": "PRS_EXPORT", "sqm_rank2_KWG1162.csv": "PRS_EXPORT",
           "qpsk_s_KWG1162.csv": "PRS_EXPORT", "5G_Nhael_ZMG_IP197.xml": "PRS_TEMPLATE",
           "LTE_Cell_WholeNetwork_69.csv": "WHOLENET", "NR_Cell_WholeNetwork_197.csv": "WHOLENET",
           "SSV_5G_v12_JABO_20261002.xlsb": "SSV_5G", "TA_SSH_5G.xlsx": "TA_SSH", "MML_mml5g_081940.txt": "MML",
           "KPI_5G_DU_CELL_mapping.zip": "PMOWS_MAPPING"}
    pm = ROOT / "tests" / "golden_f1" / "data" / "input_kwg1082"
    paths = [FIX / k for k in exp] + [pm / "20261002_4G_Hourly.csv", pm / "20261002_4G_Hourly_SF.csv"]
    exp.update({"20261002_4G_Hourly.csv": "PMOWS_4G_XL", "20261002_4G_Hourly_SF.csv": "PMOWS_4G_SF"})
    ok, bad = inbox.detect_many(paths)
    got = {d.path.name: d.jenis for d in ok}
    wrong = {k: (got.get(k), v) for k, v in exp.items() if got.get(k) != v}
    if wrong or bad:
        return "FAIL", f"salah {wrong} gagal {bad}"
    try:
        inbox.detect(ROOT / "README.md")
        return "FAIL", "berkas tak dikenal tidak ditolak"
    except Exception:  # noqa: BLE001
        pass
    return "PASS", f"{len(exp)} berkas nyata dikenali benar; SF dari header (nama *_SF tidak dipakai); tak dikenal → Ambigu"


@gate("G2.2", "Tracker: snapshot, ringkasan ZMG, diff harian")
def g_tracker():
    # dua mode: angka patokan bila Tracker 2 Okt (tempat angka direkam) ada; selain itu invarian lintas versi
    from core import tracker_snapshot as T
    patokan = TD.cari("master_tracker", "2-Oct")
    p = patokan or TD.cari("master_tracker")
    if not p:
        return "PENDING", f"Master Tracker tidak ada ({TD.sumber()})"
    s = T.read_master(p)
    sm = T.summary(s)
    got = {"site": sm["site"], **{k: sm["status"].get(k) for k in ("Done", "Locked", "Pending")}}
    if patokan:
        mode = "patokan 2 Okt"
        exp = {"site": 4310, "Done": 3174, "Locked": 968, "Pending": 97}
        if got != exp:
            return "FAIL", f"[{mode}] {got} != {exp}"
    else:
        mode = f"invarian ({p.name[-22:]})"
        salah = []
        if sm["site"] <= 0 or sum(sm["status"].values()) != sm["site"]:
            salah.append(f"Σ status {sum(sm['status'].values())} ≠ site {sm['site']}")
        if s["Site ID Final"].duplicated().any():
            salah.append("Site ID Final ganda")
        if not s.attrs.get("dated") or not sm.get("cluster"):
            salah.append("header bertanggal / cluster kosong")
        if salah:
            return "FAIL", f"[{mode}] " + "; ".join(salah)
    b = s.copy()
    i = b.index[b["Site ID Final"] == "JAW-JB-KWG-8525"][0] if (b["Site ID Final"] == "JAW-JB-KWG-8525").any() \
        else b.index[b["MOCN Status"] != "Done"][0]
    b.loc[i, "MOCN Status"] = "Done"
    d = T.diff(s, b.drop(index=b.index[5]))
    if d.ringkas() != {"site_baru": 0, "site_hilang": 1, "MOCN Status": 1}:
        return "FAIL", f"[{mode}] diff {d.ringkas()}"
    nyata = ""
    vs = sorted(TD.semua("master_tracker"), key=lambda x: x.name)
    if len(vs) >= 2 and not patokan:                     # diff nyata antar dua versi terakhir (tanpa angka patokan)
        nyata = f"; diff nyata {vs[-2].name[-22:-12]}→{vs[-1].name[-22:-12]}: {T.diff(T.read_master(vs[-2]), s).ringkas()}"
    return "PASS", (f"[{mode}] ZMG {got}; header bertanggal dinormalisasi {len(s.attrs['dated'])}; "
                    f"diff sintetis menangkap 1 status + 1 site hilang{nyata}")


@gate("G2.3", "Monitor: 9 KPI SSH 5G identik dengan SSV 5G v12")
def g_monitor5g():
    from core import monitor as M
    f = FIX / "SSV_5G_v12_JABO_20261002.xlsb"
    t, raw = M.targets_ssv5g(f), M.raw5g(f)
    exp = {"User Downlink Average Throughput": 54.76155547528584, "User Uplink Average Throughput": 3.1488860898738134,
           "SgNB Drop Rate": 0.3111387678904792, "SgNB Add Success Rate": 98.8565205554043,
           "DL Spectrum efficiency": 2.746527962897544, "UL RSSI": -112.0, "DL+UL Volume (GB)": 73.19421719999998,
           "PSSector Change Success Rate": 98.1378763866878, "CQI": 10.76886880874966}
    hs = {h.kpi: h for h in M.eval_5g(raw, t, "JAW-JB-CBI-8876", "2026-09-29", "2026-10-01")}
    bad = {k: (hs[k].nilai, v) for k, v in exp.items() if hs.get(k) is None or abs(hs[k].nilai - v) > 1e-9}
    st = {h.status for h in hs.values()}
    if bad:
        return "FAIL", f"nilai beda {bad}"
    if st != {"LULUS", "INFO"}:
        return "FAIL", f"status {st}"
    return "PASS", f"9/9 nilai identik; target dari Summary Tower (Fix Target) #{t[0].versi}; status {sorted(st)}"


@gate("G2.4", "Monitor: data tidak lengkap ≠ gagal (TA dengan ISD 0)")
def g_ta():
    import pandas as pd
    from python_calamine import CalamineWorkbook
    from core import monitor as M
    r = CalamineWorkbook.from_path(str(FIX / "TA_SSH_5G.xlsx")).get_sheet_by_index(0).to_python()
    d = M.ta_check(pd.DataFrame(r[1:], columns=r[0]))
    n = int((d.status_monitor == M.KURANG).sum())
    over = int((d["Remark Status"].astype(str) == "Overshoot").sum())
    return ("PASS", f"{n}/{len(d)} sel DATA_TIDAK_LENGKAP; {over} label 'Overshoot' berkas tidak dipakai") \
        if n == len(d) else ("FAIL", f"{n}/{len(d)}")


@gate("G2.5", "Monitor: ringkasan hygiene yang bertentangan dengan detail tertangkap")
def g_hyg():
    p = TD.cari("hygiene")
    if not p:
        return "PENDING", f"Hygiene Report tidak ada ({TD.sumber()})"
    from core import monitor as M
    df = M.hygiene_asm_check(p)
    ok = len(df) == 1 and df.iloc[0].tower == "JAW-JB-CBI-0545" and df.iloc[0].status_detail == "GAGAL"
    return ("PASS", "CBI-0545: ringkasan Pass 7,875 dB vs detail GAGAL (target Δ<6 dB)") if ok else ("FAIL", df.to_string())


@gate("G2.6", "Monitor: insight berversi + perbandingan + usang")
def g_ins():
    from core import monitor as M
    f = FIX / "SSV_5G_v12_JABO_20261002.xlsb"
    t, raw = M.targets_ssv5g(f), M.raw5g(f)
    tmp = Path(tempfile.mkdtemp())
    a = M.make_insight("x", M.eval_5g(raw, t, "JAW-JB-CBI-8876", "2026-09-29", "2026-10-01"), {"jendela": "A"}, tmp)
    b = M.make_insight("x", M.eval_5g(raw, t, "JAW-JB-CBI-8876", "2026-10-05", "2026-10-06"), {"jendela": "B"}, tmp)
    c = M.compare(a, b)
    files = sorted(p.name for p in tmp.glob("*.json"))
    shutil.rmtree(tmp, ignore_errors=True)
    berubah = int((c.jenis == "berubah").sum())
    if files != ["x_v1.json", "x_v2.json"] or not berubah or M.stale(a, {"jendela": "B"}) != ["jendela"]:
        return "FAIL", f"{files} berubah={berubah}"
    return "PASS", f"v1+v2 tersimpan; {berubah} temuan berubah ke DATA_TIDAK_LENGKAP (jendela tanpa data); sebab tercatat"


@gate("G2.7", "Arsip PRS: ingest idempoten, terpisah dari arsip PMOWS")
def g_prs():
    from core.archive import prs_ingest
    tmp = Path(tempfile.mkdtemp())
    logs = []
    a = prs_ingest.ingest(FIX / "sqm_rank2_KWG1162.csv", tmp, "69", logs.append)
    b = prs_ingest.ingest(FIX / "sqm_rank2_KWG1162.csv", tmp, "69", logs.append)
    shutil.rmtree(tmp, ignore_errors=True)
    ok = a["status"] == "masuk" and b["status"] == "lewat" and a["site"] == ["JAW-JB-KWG-1162"]
    return ("PASS", f"{a['baris']:,} baris, {a['partisi']} partisi; ulang → lewat") if ok else ("FAIL", f"{a} {b}")


@gate("G2.8", "core (termasuk modul F2) tanpa tkinter")
def g_notk():
    code = ("import sys,os,importlib; sys.modules['tkinter']=None; sys.path.insert(0,%r)\n"
            "n=0\nfor r,_,fs in os.walk(%r):\n  for f in fs:\n    if f.endswith('.py'):\n"
            "      m=os.path.relpath(os.path.join(r,f),%r)[:-3].replace(os.sep,'.').replace('.__init__','')\n"
            "      importlib.import_module(m); n+=1\nprint(n)") % (str(ROOT), str(ROOT / "core"), str(ROOT))
    r = subprocess.run([sys.executable, "-W", "ignore", "-c", code], capture_output=True, text=True,
                       env={**os.environ, "RNO_WORKBENCH_STATE": tempfile.mkdtemp()})
    return ("PASS", f"{r.stdout.strip()} modul") if r.returncode == 0 else ("FAIL", r.stderr[-300:])


@gate("G2.9", "jendela tunggal: 10 tab, Masuk → arsip → draf SSH, Monitor 5G")
def g_ui():
    if not (os.environ.get("DISPLAY") or sys.platform == "win32"):   # Windows tidak punya DISPLAY
        return "PENDING", "tidak ada display (xvfb-run atau Windows)"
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
    pump(0.3)
tabs = [app.nb.tab(i, 'text') for i in app.nb.tabs()]
app.s['siteref_cache'] = {str(ROOT / 'tests/golden_f1/data/siteref_cache_all_cluster.json')!r}
from core import inbox
d = {str(ROOT / 'tests/golden_f1/data/input_kwg1082')!r}
app._data_show(inbox.detect_many([d + '/20261002_4G_Hourly.csv', d + '/20261002_4G_Hourly_SF.csv',
                                   {str(FIX / 'SSV_5G_v12_JABO_20261002.xlsb')!r}]))
app._data_process(); wait('masuk')
stat = [app.tv_in.item(i)['values'][-1] for i in app.tv_in.get_children()]
for k, v in dict(site='JAW-JB-KWG-1082', before='2026-09-27:2026-09-27', after='2026-09-29:2026-09-29',
                 tech='4G_XL', grain='1H').items(): app.ssh[k].set(v)
app._ssh_draft(); wait('ssh')
app.m_tower.set('JAW-JB-CBI-8876'); app.m_start.set('2026-09-29'); app.m_end.set('2026-10-01')
app._monitor_5g(); wait('monitor')
mon = len(app.tv_mon.get_children())
import os
out = sorted(os.listdir(app.s['harian_out'])) if os.path.exists(app.s['harian_out']) else []
drows = len(app.tv_draf.get_children()) if app.tv_draf else 0
print(len(tabs), '|'.join(stat), mon, '|'.join(out), drows, flush=True)   # flush: hasil tidak hilang bila proses jatuh saat menutup
app.destroy()
"""
    r = subprocess.run([sys.executable, "-W", "ignore", "-c", code], capture_output=True, text=True,
                       env={**os.environ, "RNO_WORKBENCH_STATE": st})
    shutil.rmtree(st, ignore_errors=True)
    out = r.stdout.strip().splitlines()[-1] if r.stdout.strip() else ""
    parts = out.split(" ")
    # 14–15 Okt: dua kali gagal diam-diam di suite penuh (stdout & stderr kosong, ±8 s) dan tidak bisa direproduksi sendirian
    # (13×) → diduga jatuh saat destroy(). Hasil uji dinilai dari baris yang sudah di-flush; rc ≠ 0 saat menutup dicatat.
    ok = (len(parts) >= 5 and parts[:1] == ["10"] and parts[1] == "selesai|selesai|selesai"   # 10 tab sejak F5 (Request)
          and parts[2] == "9" and "Draf_4G_KPI_JAW-JB-KWG-1082_" in out and parts[-1].isdigit() and int(parts[-1]) > 0)
    tutup = "" if r.returncode == 0 else f" · PERHATIAN: proses keluar rc={r.returncode} saat menutup jendela"
    return ("PASS", f"10 tab; 3 berkas Masuk selesai; draf SSH KWG-1082 tertulis (berversi) + tabel {parts[-1]} baris di app; "
                    f"Monitor 9 baris{tutup}") if ok \
        else ("FAIL", f"rc={r.returncode} · " + (out or r.stderr[-400:] or "stdout & stderr kosong"))


@gate("G2.10", "jendela tidak membeku: tiap aksi memblokir event loop < 300 ms (siteref ~1 juta cell); Tracker < 1 s")
def g_latency():
    if not (os.environ.get("DISPLAY") or sys.platform == "win32"):
        return "PENDING", "tidak ada display (xvfb-run atau Windows)"
    r = subprocess.run([sys.executable, "-W", "ignore", str(ROOT / "tests" / "ui_latency.py")], capture_output=True, text=True,
                       timeout=900)
    ms = {}
    for line in r.stdout.splitlines():
        if "|" in line:
            k, v = line.rsplit("|", 1)
            ms[k] = int(v)
    if not ms:
        return "FAIL", (r.stderr or r.stdout)[-400:]
    batas = {"muat Tracker": 1000, "jendela tampil": 2500}
    lewat = {k: v for k, v in ms.items() if v > batas.get(k, 300)}
    det = " · ".join(f"{k} {v} ms" for k, v in ms.items())
    return ("PASS", det) if not lewat else ("FAIL", f"melewati batas: {lewat} · {det}")


def main():
    for g in (g_inbox, g_tracker, g_monitor5g, g_ta, g_hyg, g_ins, g_prs, g_notk, g_ui, g_latency):
        g()
    w = max(len(d) for _, d, _, _ in R)
    md = io.StringIO()
    for gid, d, st, det in R:
        print(f"{gid}  {st:8} {d:<{w}}  {det}")
        md.write(f"| {gid} | {d} | **{st}** | {det} |\n")
    if "--md" in sys.argv:
        (ROOT / "tests" / "GATE_F2.md").write_text(
            "# Gerbang F2\n\n| ID | Gerbang | Status | Detail |\n|---|---|---|---|\n" + md.getvalue(), encoding="utf-8")
    return 1 if any(st == "FAIL" for _, _, st, _ in R) else 0


if __name__ == "__main__":
    sys.exit(main())
