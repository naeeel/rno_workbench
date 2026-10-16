#!/usr/bin/env python3
"""tests/run_gates_f10.py — gerbang F10: uji ZMG_Harian 15 Okt (log 18:00): inbox sub-report = ingest arsip saja, 5G_TA kepala
'Date', label cell ASM, label 'Avail vs cell down', mesin hitung tunggal rno_kpi_trend, daftar site hygiene mentah.
Fixture: tests/fixtures/f10 = CSV asli ZMG_Harian IP69/IP197 15 Okt, disaring ke 10 site uji (kepala & preamble asli)."""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FX = ROOT / "tests" / "fixtures" / "f10"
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


def asli(pola: str) -> list[Path]:
    """CSV asli 15 Okt (seluruh jaringan) bila ada di laptop: test_data_paths.json 'zmg_harian_1015' (folder)."""
    try:
        d = json.loads((ROOT / "tests" / "test_data_paths.json").read_text(encoding="utf-8")).get("zmg_harian_1015", "")
    except (OSError, ValueError):
        d = ""
    return sorted(Path(d).glob(pola)) if d and Path(d).is_dir() else []


@gate("G10.1", "Inbox: sub-report ZMG_Harian (4G_TA/ASM/RSSI, 5G_TA/RSSI) = ingest arsip saja; tidak ada validasi/salin Workable")
def g_inbox():
    from core import arsip_kpi as A, inbox as IB
    bad = []
    t = Path(tempfile.mkdtemp())
    fs = sorted(FX.glob("ZMG_Harian_*.csv"))
    ok, gagal = IB.detect_many(fs)
    if gagal or len(ok) != len(fs):
        bad.append(f"deteksi gagal: {[(p.name, e[:60]) for p, e in gagal]}")
    for d in ok:
        if d.jenis == "PRS_RESULT" and d.info.get("workable"):
            bad.append(f"{d.path.name} dianggap Workable")
        try:
            A.ingest(d.path, t / "kpi", log=q)
            e = IB.entitas_cell(d)                  # % ter-resolve: baca longgar, tanpa kontrak Workable
        except Exception as ex:  # noqa: BLE001
            bad.append(f"{d.path.name}: {type(ex).__name__} {str(ex)[:80]}")
            continue
        if ("4G_ASM" in d.path.name) != (e is None):
            bad.append(f"{d.path.name}: entitas {'None' if e is None else len(e)}")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    blok = ui[ui.index("def _resolve_rate"):ui.index("def _peta_store")]
    if "WP.read_prs_csv" in blok or "IB.entitas_cell(d)" not in blok or "% ter-resolve tidak dihitung" not in ui:
        bad.append("UI: % ter-resolve masih memakai pembaca Workable / tidak dijaga")
    kat = A.katalog(t / "kpi")
    shutil.rmtree(t, ignore_errors=True)
    subs = sorted({r.get("report", "") for r in kat})
    return ("PASS", f"{len(fs)} CSV fixture terdeteksi tanpa galat (tidak ada yang dianggap Workable); arsip {len(kat)} batch {subs}; "
                    "% ter-resolve longgar (ASM → '– objek bukan cell'); galat resolve tidak menggagalkan berkas") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G10.2", "5G_TA (DAY) kepala 'Date,gNodeB Name,Cell Name,NR Cell ID,…' dikenali → arsip 5G 1d")
def g_5g_ta():
    from core import arsip_kpi as A, inbox as IB
    bad = []
    t = Path(tempfile.mkdtemp())
    hasil = []
    pakai = asli("ZMG_Harian_*(5G_TA).csv")
    harap = {"IP69": 37192, "IP197": 26904}
    for f in (pakai or sorted(FX.glob("ZMG_Harian_*(5G_TA).csv"))):
        d = IB.detect(f)
        if (d.jenis, d.tech, d.info.get("workable")) != ("PRS_RESULT", "5G", False):
            bad.append(f"{f.name}: {d.jenis} {d.tech}")
            continue
        A.ingest(f, t / "kpi", log=q)
        r = A.katalog(t / "kpi")[-1]
        ip = "IP69" if "IP69" in f.name else "IP197"
        hasil.append(f"{ip} {int(r['baris']):,} baris {r['tech']} {r['grain']}")
        if (r["tech"], r["grain"], r["tgl_min"]) != ("5G", "1d", "2026-10-15") or (pakai and int(r["baris"]) != harap[ip]):
            bad.append(f"{f.name}: {r['tech']} {r['grain']} {r['tgl_min']} {r['baris']} baris")
    import duckdb
    con = duckdb.connect()
    kol = A.view(con, t / "kpi", "5G", "1d", "v", "PRS")
    n_ta = con.execute('SELECT COUNT(*) FROM v WHERE "N.RA.TA.UE.Index0" IS NOT NULL').fetchone()[0] if "N.RA.TA.UE.Index0" in kol else 0
    con.close()
    if not n_ta:
        bad.append("N.RA.TA.UE.Index0 tidak ada di arsip 5G 1d")
    shutil.rmtree(t, ignore_errors=True)
    sumber = "CSV asli (seluruh jaringan)" if pakai else "fixture (CSV asli belum ada di laptop → jumlah baris tidak dicek)"
    return ("PASS", f"{sumber}: {'; '.join(hasil)}; N.RA.TA.UE.Index0 terisi {n_ta:,} baris") if not bad         else ("FAIL", "; ".join(bad[:4]))


@gate("G10.3", "Label arsip ASM: jumlah cell = (eNodeB Name, Local cell ID) unik, bukan baris × sector equipment")
def g_asm_cell():
    import pandas as pd
    from core import arsip_kpi as A
    bad, hasil = [], []
    t = Path(tempfile.mkdtemp())
    for f in (asli("ZMG_Harian_*(4G_ASM).csv") or sorted(FX.glob("ZMG_Harian_*(4G_ASM).csv"))):
        lines = f.read_text(encoding="utf-8-sig").splitlines()
        i = next(k for k, l in enumerate(lines) if l.startswith("Date,"))
        raw = pd.read_csv(f, skiprows=i, dtype=str, encoding="utf-8-sig")
        raw = raw[raw["Date"].str.match(r"\d{4}-", na=False)]
        harap = raw[["eNodeB Name", "Local cell ID"]].drop_duplicates().shape[0]
        pesan = []
        A.ingest(f, t / "kpi", log=pesan.append)
        r = A.katalog(t / "kpi")[-1]
        hasil.append(f"{'IP69' if 'IP69' in f.name else 'IP197'} {int(r['baris']):,} baris → {int(r['cell']):,} cell")
        if int(r["cell"]) != harap or int(r["cell"]) >= int(r["baris"]) or "(cell × sector equipment)" not in " ".join(pesan):
            bad.append(f"{f.name}: cell {r['cell']} (harap {harap}), baris {r['baris']}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", "; ".join(hasil) + " (= eNodeB+LocalCell unik dari CSV)") if not bad else ("FAIL", "; ".join(bad[:3]))


@gate("G10.4", "Sheet 'Avail vs cell down': label 'Unavail.Sys = 0 (lock / cell tidak ter-setup)' + kolom 'Alarm SSH tracker'; "
               "kandidat pengecualian tidak ditulis")
def g_alarm():
    from core import ssh_tracker as ST, workable_prs as WP
    bad = []
    f9 = ROOT / "tests" / "fixtures" / "f9"
    peng = ROOT / "data" / "workable_band_pengecualian.csv"
    isi0 = peng.read_bytes()
    semua = WP.baca(sorted((f9 / "real_1315").glob("4G_Workable_Daily_IP*.csv")), None, log=q)
    ssh, _ = ST.read(f9 / "remaining_SSH_14oct_update2.xlsx")
    bd = WP.tambah_alarm(WP.banding_avail(semua, "2026-10-15", 99.0, {}), WP.alarm_tracker(ssh))
    sh = bd["sheet"].set_index("Site")
    if "lock manual" in " ".join(sh["Sebab"]) or "Alarm SSH tracker" not in sh.columns:
        bad.append(f"label/kolom: {sorted(set(sh['Sebab']))}")
    for s, kata in (("JAW-JB-CKR-1658", "BBU CPRI Optical Module"), ("JAW-JB-KWG-2080", "Board Not In Position")):
        if not str(sh.at[s, "Sebab"]).startswith(WP.SEBAB_SYS0) or kata not in str(sh.at[s, "Alarm SSH tracker"]):
            bad.append(f"{s}: {sh.at[s, 'Sebab']} · {sh.at[s, 'Alarm SSH tracker']}")
    lk = bd["lock"].set_index(["site", "band"])
    if "Board Not In Position" not in lk.at[("JAW-JB-KWG-2080", "L2300"), "alasan"]             or not lk["alasan"].str.startswith("Unavail.Sys=0?").all():
        bad.append(f"alasan: {lk.at[('JAW-JB-KWG-2080', 'L2300'), 'alasan']}")
    if peng.read_bytes() != isi0:
        bad.append("workable_band_pengecualian.csv berubah")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "WP.tambah_alarm(bd, WP.alarm_tracker(ssh_semua" not in ui or "lock manual =" in ui:
        bad.append("UI: kolom alarm tidak diisi / label lama")
    n = int(sh["Sebab"].str.startswith(WP.SEBAB_SYS0).sum())
    return ("PASS", f"data nyata 13–15 Okt: {n} site '{WP.SEBAB_SYS0}'; CKR-1658 alarm '{str(sh.at['JAW-JB-CKR-1658', 'Alarm SSH tracker'])[:45]}…', "
                    f"KWG-2080 '{str(sh.at['JAW-JB-KWG-2080', 'Alarm SSH tracker'])[:30]}…'; alasan kandidat memuat alarm; "
                    "pengecualian.csv tidak berubah") if not bad else ("FAIL", "; ".join(bad[:4]))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_inbox, g_5g_ta, g_asm_cell, g_alarm]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
