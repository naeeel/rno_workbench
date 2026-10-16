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


def _jalur(kunci: str) -> Path | None:
    try:
        v = json.loads((ROOT / "tests" / "test_data_paths.json").read_text(encoding="utf-8")).get(kunci, "")
    except (OSError, ValueError):
        v = ""
    return Path(v) if v and Path(v).exists() else None


def _hygiene_f10(cfg):
    """Fixture f10 → arsip sementara → hygiene mentah 15 Okt untuk 10 site uji → {sheet: DataFrame}."""
    import re as _re
    from openpyxl import load_workbook
    import pandas as pd
    from core import arsip_kpi as A, hygiene_mentah as HM
    t = Path(tempfile.mkdtemp())
    sites = set()
    for f in sorted(FX.glob("ZMG_Harian_*.csv")):
        A.ingest(f, t / "kpi", log=q)
        sites |= set(_re.findall(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})#", f.read_text(encoding="utf-8-sig")))
    fs, tanpa = HM.ekspor(t / "kpi", "2026-10-15", "2026-10-15", {s: "X" for s in sorted(sites)}, t / "o", log=q, cfg=cfg)
    wb = load_workbook(fs[0], read_only=True)
    out = {}
    for ws in wb.worksheets:
        r = list(ws.values)
        out[ws.title] = pd.DataFrame(r[1:], columns=r[0]) if len(r) > 1 else pd.DataFrame()
    wb.close()
    shutil.rmtree(t, ignore_errors=True)
    return out, tanpa


def _sama(a, b, kunci):
    """Selisih numerik maks antara dua tabel (kunci sama); None bila baris/kunci tidak sama."""
    import numpy as np
    import pandas as pd
    a = a.copy(); b = b.copy()
    for d in (a, b):
        d["Date"] = d["Date"].astype(str).str[:10]
    a, b = a.set_index(kunci).sort_index(), b.set_index(kunci).sort_index()
    if list(a.index) != list(b.index):
        return None
    m = 0.0
    for c in [c for c in b.columns if c in a.columns and c != "Flag"]:
        x, y = pd.to_numeric(a[c], errors="coerce").to_numpy(float), pd.to_numeric(b[c], errors="coerce").to_numpy(float)
        if (np.isnan(x) != np.isnan(y)).any():
            return float("inf")
        d = np.abs(x - y)[~np.isnan(x)]
        m = max(m, float(d.max()) if len(d) else 0.0)
    return m


@gate("G10.5", "Mesin hitung tunggal core/kpi_trend (salinan apa adanya RNO_KPI_Trend): hygiene mentah = hasil exe; ASM & 5G TA "
               "cocok catatan; nama cell ASM dari 4G_TA/4G_RSSI; ambang dari Pengaturan → Cfg")
def g_kpi_trend():
    import hashlib
    import re as _re
    import subprocess
    import pandas as pd
    from core import kpi_trend as K
    bad, ket = [], []
    md5 = hashlib.md5((ROOT / "core" / "kpi_trend" / "rno_kpi_trend.py").read_bytes()).hexdigest()
    src = _jalur("kpi_trend_src")
    if md5 != K.SUMBER_VERSI["md5"] or (src and hashlib.md5(src.read_bytes()).hexdigest() != md5):
        bad.append(f"salinan kpi_trend berubah (md5 {md5})")
    hm = (ROOT / "core" / "hygiene_mentah.py").read_text(encoding="utf-8")
    if "def rata_ta" in hm or "TA4_BOBOT" in hm or "nanmax" in hm:
        bad.append("rumus TA/ASM duplikat masih di hygiene_mentah")
    cfg = K.cfg_dari_pengaturan({})
    h, _ = _hygiene_f10(cfg)
    asm = h["4G_ASM"]
    harap = {"JAW-JB-CKR-1403": {"5", "6", "8", "9"}, "JAW-JB-CKR-1599": {"5", "8"}, "JAW-JB-KWG-2022": {"16"},
             "JAW-BT-TNG-1627": {"5", "8"}}
    for s, lcs in harap.items():
        x = asm[(asm["Tower ID"] == s) & (pd.to_numeric(asm["ASM imbalance (dB)"], errors="coerce") > 6)]
        dapat = {str(int(float(v))) for v in x["Local cell ID"]}
        if dapat != lcs:
            bad.append(f"ASM {s}: LC {sorted(dapat)} (harap {sorted(lcs)})")
    ket.append("ASM > 6: " + " · ".join(f"{s[-8:]} LC{'/'.join(sorted(v, key=int))}" for s, v in harap.items()))
    if asm["Cell Name"].astype(str).str.contains("/LC").any():
        bad.append(f"ASM tanpa nama cell: {asm.loc[asm['Cell Name'].astype(str).str.contains('/LC'), 'Cell Name'].head(3).tolist()}")
    t5 = h["5G_TA"]
    for c in ("531", "532"):
        r = t5[(t5["Tower ID"] == "JAW-JK-CKG-0081") & t5["Cell Name"].astype(str).str.contains(f"_{c}_")].iloc[0]
        if abs(r["Avg TA (m)"] - 215) > 5 or abs(r["TA P90 (m)"] - 380) > 5:
            bad.append(f"5G TA CKG-0081 {c}: {r['Avg TA (m)']:.0f}/{r['TA P90 (m)']:.0f}")
        ket.append(f"CKG-0081 {c}: Avg TA {r['Avg TA (m)']:.0f} m, P90 {r['TA P90 (m)']:.0f} m")
    # = jalur exe: process() langsung pada CSV asli fixture (kode yang sama dengan RNO_KPI_Trend.exe)
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        Rx = K.process([str(f) for f in sorted(FX.glob("ZMG_Harian_*.csv"))], K.Cfg(), log=q)
    sel = []
    for tab, kunci in (("Harian_4G_Cell", ["Date", "Cell Name"]), ("Harian_5G_Cell", ["Date", "Cell Name"]),
                       ("5G_NI_Harian", ["Date", "Cell Name"])):
        src_t = Rx.tables["NR_NI_Daily_Cell" if tab == "5G_NI_Harian" else tab]
        dd = _sama(h[tab], src_t, kunci) if tab in h else None
        sel.append(f"{tab} {dd if dd is not None else 'beda baris'}")
        if dd is None or dd > 1e-9:
            bad.append(f"{tab} ≠ process(): {dd}")
    exe = _jalur("kpi_trend_exe")
    if exe:                                   # RNO_KPI_Trend.exe sungguhan (mode baris perintah) → workbook → banding
        o = Path(tempfile.mkdtemp()) / "kt.xlsx"
        r = subprocess.run([str(exe), *map(str, sorted(FX.glob("ZMG_Harian_*.csv"))), "-o", str(o), "--cli"],
                           capture_output=True, text=True, timeout=300)
        if not o.exists():
            bad.append(f"exe gagal: {r.stdout[-200:]} {r.stderr[-200:]}")
        else:
            for tab in ("Harian_4G_Cell", "Harian_5G_Cell"):
                raw = pd.read_excel(o, sheet_name=tab, header=None)
                i = next(k for k in range(min(10, len(raw))) if "Date" in [str(v) for v in raw.iloc[k]])
                xt = pd.read_excel(o, sheet_name=tab, header=i)
                dd = _sama(h[tab], xt.rename(columns={"Site": "Tower ID"}), ["Date", "Cell Name"])
                sel.append(f"exe {tab} {dd if dd is not None else 'beda baris'}")
                if dd is None or dd > 1e-6:
                    bad.append(f"{tab} ≠ RNO_KPI_Trend.exe: {dd}")
            shutil.rmtree(o.parent, ignore_errors=True)
    # ambang dari Pengaturan → Cfg (kt_asm_ambang 7: TNG-1627 8,5 dB flag, KWG-2022 6,6 dB tidak)
    h7, _ = _hygiene_f10(K.cfg_dari_pengaturan({"kt_asm_ambang": "7"}))
    hc = h7["Harian_4G_Cell"]
    f_tng = " ".join(map(str, hc.loc[hc["Tower ID"] == "JAW-BT-TNG-1627", "Flag"]))
    f_kwg = " ".join(map(str, hc.loc[hc["Tower ID"] == "JAW-JB-KWG-2022", "Flag"]))
    if "ASM>7dB" not in f_tng or "ASM>" in f_kwg:
        bad.append(f"Cfg dari Pengaturan: TNG {f_tng[:40]} / KWG {f_kwg[:40]}")
    return ("PASS", f"kpi_trend v{K.VERSION} md5 = sumber; {'; '.join(ket)}; selisih maks vs mesin: {', '.join(sel)}; "
                    "kt_asm_ambang 7 → flag ASM>7dB") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G10.6", "Daftar site hygiene mentah: default remaining SSH = Workable (urut Priority) + konteks Priority/KPI/Hygiene; "
               "pilihan lain; log sumber, jumlah, site tanpa data + sebab")
def g_daftar_site():
    import re as _re
    import pandas as pd
    from openpyxl import load_workbook
    from core import arsip_kpi as A, hygiene_mentah as HM, kpi_trend as K, ssh_tracker as ST
    bad = []
    f9 = ROOT / "tests" / "fixtures" / "f9"
    kx = HM.konteks_workable(f9 / "Workable_Remaining_SSH_2026-10-13_PRS_fixCellDown.xlsx")
    sc, ket = HM.daftar_site(HM.SUMBER_SITE[0], kx)
    if list(sc) != list(kx.sort_values("Rank")["Site"]) or len(sc) != 152 or "urut Priority" not in ket:
        bad.append(f"default: {len(sc)} site · {ket}")
    rem = ST.remaining(ST.read(f9 / "remaining_SSH_14oct_update2.xlsx")[0])
    sc2, ket2 = HM.daftar_site(HM.SUMBER_SITE[0], None, rem)
    if not sc2 or "tracker" not in ket2:
        bad.append(f"tanpa Workable: {ket2}")
    for nm, kw, n in ((HM.SUMBER_SITE[1], {"tarik": ["A", "B"]}, 2), (HM.SUMBER_SITE[2], {"plan": {"A": "c"}}, 1),
                      (HM.SUMBER_SITE[3], {"manual": ["X", "Y", "Z"]}, 3)):
        s_, k_ = HM.daftar_site(nm, kx, **kw)
        if len(s_) != n:
            bad.append(f"{nm}: {len(s_)}")
    # ekspor dengan konteks: kolom Priority Class / KPI Status / Hygiene Class, urutan = daftar, sebab tanpa data
    t = Path(tempfile.mkdtemp())
    for f in sorted(FX.glob("ZMG_Harian_*.csv")):
        A.ingest(f, t / "kpi", log=q)
    uji = [s for s in kx["Site"]
           if s in {"JAW-JB-CKR-1403", "JAW-JB-CKR-1599", "JAW-JB-KWG-2022", "JAW-JB-CKR-1658", "JAW-JB-KWG-2080",
                    "JAW-JB-KWG-1082"}] + ["JAW-JB-BKS-1220"]                      # BKS-1220: tidak ada di fixture
    log_ = []
    fs, tanpa = HM.ekspor(t / "kpi", "2026-10-15", "2026-10-15", {s: "" for s in uji}, t / "o", log=log_.append,
                          cfg=K.Cfg(), konteks=kx)
    wb = load_workbook(fs[0], read_only=True)
    r = list(wb["4G_TA"].values)
    t4 = pd.DataFrame(r[1:], columns=r[0])
    wb.close()
    shutil.rmtree(t, ignore_errors=True)
    if list(t4.columns[2:5]) != HM.KONTEKS or list(dict.fromkeys(t4["Tower ID"])) != [s for s in uji if s in set(t4["Tower ID"])]:
        bad.append(f"konteks/urutan: {list(t4.columns[:5])} {list(dict.fromkeys(t4['Tower ID']))[:3]}")
    sb = tanpa.set_index("Tower ID")
    if "tidak ada di tarikan" not in str(sb.at["JAW-JB-BKS-1220", "Sebab"]) or "Priority Class" not in sb.columns:
        bad.append(f"sebab: {sb.get('Sebab', pd.Series()).to_dict()}")
    if not any(m.startswith("hygiene mentah per sheet:") for m in log_):
        bad.append("log per sheet tidak ada")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "HM.daftar_site(sumber, konteks, rem, tarik, plan, manual)" not in ui or "values=HM.SUMBER_SITE" not in ui \
            or "daftar site = %s · %d site" not in ui or "tanpa data %s: %s" not in ui:
        bad.append("UI: pilihan daftar site / log")
    return ("PASS", f"default: {ket} (remaining SSH tracker aktif = Workable); tanpa Workable: {ket2}; pilihan tab Tarik / "
                    f"Submission Plan / manual; ekspor: kolom {', '.join(HM.KONTEKS)} dari Workable, urutan Priority; sebab "
                    f"BKS-1220 '{sb.at['JAW-JB-BKS-1220', 'Sebab'][:40]}…'") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G10.7", "Hygiene mentah: sebab tanpa data dipisah — 'tidak punya 5G/4G (tidak ada di whole-network)' vs 'punya tapi tidak "
               "ada di tarikan' (hanya yang kedua = data kurang)")
def g_sebab_wn():
    from core import arsip_kpi as A, hygiene_mentah as HM, kpi_trend as K
    bad = []
    t = Path(tempfile.mkdtemp())
    for f in sorted(FX.glob("ZMG_Harian_*.csv")):
        A.ingest(f, t / "kpi", log=q)
    uji = ["JAW-JB-CKR-1658", "JAW-JB-CKR-1403", "JAW-JB-KWG-0065", "BAL-BA-MGW-0067", "JAW-JB-BKS-1220"]
    log_ = []
    _, tanpa = HM.ekspor(t / "kpi", "2026-10-15", "2026-10-15", {s: "" for s in uji}, t / "o", log=log_.append,
                         cfg=K.Cfg(), wholenet=FX / "wholenet")
    shutil.rmtree(t, ignore_errors=True)
    tb = tanpa.set_index("Tower ID")
    harap = {  # site: (Tanpa data, potongan sebab)
        "JAW-JB-CKR-1658": (0, ["tidak punya 5G (tidak ada di whole-network NR)"]),        # 4G saja → bukan data kurang
        "JAW-JB-CKR-1403": (0, []),                                                          # 4G + 5G lengkap
        "JAW-JB-KWG-0065": (3, ["tidak punya 5G", "punya 4G tapi tidak ada di tarikan (4G_TA, 4G_ASM, 4G_RSSI)"]),
        "BAL-BA-MGW-0067": (5, ["punya 4G tapi tidak ada di tarikan", "punya 5G tapi tidak ada di tarikan"]),  # bukan di fixture tarikan
        "JAW-JB-BKS-1220": (0, ["tidak punya 4G", "tidak punya 5G"]),                       # tidak ada di whole-network fixture
    }
    for s, (n, kata) in harap.items():
        sb = str(tb.at[s, "Sebab"])
        if int(tb.at[s, "Tanpa data"]) != n or any(k not in sb for k in kata) or (not kata and sb):
            bad.append(f"{s}: {tb.at[s, 'Tanpa data']} · {sb}")
    if not any("whole-network (" in m for m in log_):
        bad.append("log tanggal whole-network")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if 'wholenet=s.get("wholenet")' not in ui or "tidak punya sebagian teknologi" not in ui:
        bad.append("UI: wholenet tidak diteruskan / log")
    return ("PASS", "CKR-1658 4G saja → 'tidak punya 5G' (bukan data kurang); KWG-0065 → 3 sheet 4G kurang + tidak punya 5G; "
                    "MGW-0067 punya 4G+5G tapi tidak ada di tarikan → 5; BKS-1220 tidak di whole-network → tidak punya; "
                    "site yang ada di tarikan dianggap punya teknologi walau whole-network lebih tua") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G10.8", "Sheet 'ASM vs tracker': Issue Subcategory 06.x di SSH tracker vs ASM > 6 dB hari itu — masih > 6 / sudah normal "
               "(kandidat tutup) / temuan baru")
def g_asm_tracker():
    import pandas as pd
    from core import arsip_kpi as A, hygiene_mentah as HM, kpi_trend as K, ssh_tracker as ST
    bad = []
    t = Path(tempfile.mkdtemp())
    for f in sorted(FX.glob("ZMG_Harian_*.csv")):
        A.ingest(f, t / "kpi", log=q)
    ssh = ST.read(ROOT / "tests" / "fixtures" / "f9" / "remaining_SSH_14oct_update2.xlsx")[0]
    # kasus 'sudah normal': CKR-1658 (ASM ≤ 6 dB hari itu) diberi kode 06.1 sintetis
    ssh = pd.concat([ssh[ssh["ID"] != "JAW-JB-CKR-1658"],
                     pd.DataFrame([{"ID": "JAW-JB-CKR-1658", "Issue Subcategory": "Open_06.1. ASM criteria > 6 dBm_uji"}])])
    sites = ["JAW-JB-CKR-1403", "JAW-JB-CKR-1599", "JAW-JB-KWG-2022", "JAW-BT-TNG-1627", "JAW-JK-CKG-0081", "JAW-JB-CKR-1658",
             "JAW-JB-KWG-2080", "JAW-JB-KWG-1082", "JAW-JK-CKG-0379", "JAW-JB-KWG-1982"]
    fs, _ = HM.ekspor(t / "kpi", "2026-10-15", "2026-10-15", {s: "" for s in sites}, t / "o", log=q, cfg=K.Cfg(), ssh=ssh)
    d = pd.read_excel(fs[0], sheet_name="ASM vs tracker").set_index("Tower ID")
    shutil.rmtree(t, ignore_errors=True)
    harap = {"JAW-JB-CKR-1403": ("masih > 6 dB", "LC5 7.4, LC8 7.3, LC6 7.0, LC9 6.5"),
             "JAW-JB-CKR-1599": ("masih > 6 dB", "LC8 6.7, LC5 6.4"),
             "JAW-JK-CKG-0379": ("masih > 6 dB", "LC131 11.4"),
             "JAW-JB-CKR-1658": ("sudah normal (kandidat tutup)", ""),
             "JAW-JB-KWG-1082": ("tidak ada di tracker tapi > 6 dB (temuan baru)", "LC5 7.0"),
             "JAW-JB-KWG-2022": ("kode bukan 06.x, ASM disebut di detail tracker — masih > 6 dB", "LC16 6.6"),
             "JAW-BT-TNG-1627": ("kode bukan 06.x, ASM disebut di detail tracker — masih > 6 dB", "LC5 8.5, LC8 8.0")}
    for s, (st, cel) in harap.items():
        if s not in d.index or d.at[s, "Status"] != st or str(d.at[s, "Cell ASM > ambang (LC + nilai)"]).replace("nan", "") != cel:
            bad.append(f"{s}: {d.loc[s].to_dict() if s in d.index else 'tidak ada'}")
    if "ASM 7-Oct" not in str(d.at["JAW-JB-CKR-1403", "ASM di Detail Hygiene"]) or "06.1" not in str(d.at["JAW-JB-CKR-1403", "Kode tracker"]):
        bad.append(f"kode/detail CKR-1403: {d.at['JAW-JB-CKR-1403', 'Kode tracker']} · {d.at['JAW-JB-CKR-1403', 'ASM di Detail Hygiene']}")
    if "JAW-JK-CKG-0081" in d.index or "JAW-JB-KWG-2080" in d.index:
        bad.append("site tanpa 06.x dan tanpa ASM > 6 ikut")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "ssh=ssh_df" not in ui:
        bad.append("UI: tracker tidak diteruskan")
    return ("PASS", "CKR-1403/CKR-1599/CKG-0379 06.1 → masih > 6 dB (LC + nilai); CKR-1658 06.1 (sintetis) ASM ≤ 6 → kandidat "
                    "tutup; KWG-1082 LC5 7,0 → temuan baru; KWG-2022/TNG-1627/KWG-1982 ASM hanya di Detail Hygiene (kode 05/03/01) "
                    "→ status terpisah") if not bad else ("FAIL", "; ".join(bad[:3]))


def _baris_contoh():
    """Draf CONTOH CKG-0081 (angka rekaan) → baris draft.build (before/after per sektor + ambang laporan)."""
    import openpyxl
    from core.ssh import rules
    ws = openpyxl.load_workbook(FX / "CONTOH_Draf_SSH_4G_KPI_JAW-JK-CKG-0081.xlsx", data_only=True)["Draf 4G KPI"]
    baris = []
    for r in ws.iter_rows(min_row=6, values_only=True):
        if r[0] and r[1] is None:
            baris.append({"kategori": r[0]})
        elif r[0]:
            baris.append({"kpi": r[0], "level": r[1], "ambang_teks": r[2], "ambang": rules.parse_threshold(r[2]),
                          "before": {i: rules.to_number(r[2 + i]) for i in (1, 2, 3)},
                          "after": {i: rules.to_number(r[5 + i]) for i in (1, 2, 3)}, "belum": False,
                          "catatan": ""})
    return baris


@gate("G10.9", "Draf SSH dua vonis: laporan (profil_ssh_4g_EXP) + PIC (ambang reviewer Workable, dibaca dari berkasnya); "
               "ringkasan PASS PIC / NOT PASS laporan; profil ketiga cukup satu CSV")
def g_vonis_pic():
    import openpyxl
    from core.ssh import draft, review as RV, rules, vonis_profil as VP
    bad = []
    t = Path(tempfile.mkdtemp())
    baris = _baris_contoh()
    meta = {"site": "JAW-JK-CKG-0081", "before": ("2026-09-01", "2026-09-07"), "after": ("2026-09-09", "2026-09-15")}
    path, counts = draft.write(baris, [1, 2, 3], [], t / "d.xlsx", meta)
    ws = openpyxl.load_workbook(path)["Draf 4G KPI"]
    hd = [c.value for c in ws[5]]
    rows = {r[0]: dict(zip(hd, r)) for r in ws.iter_rows(min_row=6, values_only=True) if r[0]}
    for kpi, amb_pic in (("SE MIDBAND_18", ">1.5"), ("SE MIDBAND_21", ">1.5")):
        x = rows[kpi]
        if [x[f"Vonis S{i}"] for i in (1, 2, 3)] != ["NOT PASS"] * 3 or [x[f"Vonis PIC S{i}"] for i in (1, 2, 3)] != ["NOT PASS"] * 3 \
                or x["Ambang PIC"] != amb_pic:
            bad.append(f"{kpi}: {x}")
    if rows["SE MIDBAND_21"]["Ambang"] != ">1.7" or abs(rows["SE MIDBAND_18"]["After S2"] - 1.3855) > 1e-6:
        bad.append("ambang laporan / nilai contoh")
    harap = {"RANK2 MIDBAND_18": ">20%", "QPSK MIDBAND_18": "<50%", "CQI LOWBAND": ">7", "SE HIGHBAND": ">1.9",
             "RRC Connection Setup Success Rate": "-"}
    for k, v in harap.items():
        if rows[k]["Ambang PIC"] != v:
            bad.append(f"Ambang PIC {k}: {rows[k]['Ambang PIC']} (harap {v})")
    if rows["RRC Connection Setup Success Rate"]["Vonis PIC S1"] != "-":
        bad.append("KPI tanpa ambang PIC ≠ '-'")
    # ringkasan dihitung ulang
    pic = next(p for p in VP.tambahan([b["kpi"] for b in baris if "kpi" in b]) if p.nama == "PIC")
    n = sum(1 for b in baris if "kpi" in b for s in (1, 2, 3)
            if pic.vonis(b["kpi"], b["before"][s], b["after"][s]) == rules.PASS
            and rules.verdict(b["ambang"], b["before"][s], b["after"][s], b["kpi"]) == rules.NOT_PASS)
    if not str(ws["A4"].value).startswith(f"{n} KPI×sektor PASS di PIC tapi NOT PASS di laporan") or counts["beda_profil"]["PIC"] != n:
        bad.append(f"ringkasan: {ws['A4'].value} (harap {n})")
    # PIC dibaca dari berkas ambang Workable (bukan salinan): ubah SE L1800 di salinan berkas → vonis ikut
    import csv as _csv
    src = ROOT / "data" / "workable_daily_ambang.csv"
    rr = list(_csv.DictReader(open(src, encoding="utf-8-sig")))
    for r in rr:
        if (r["profil"], r["kpi"], r["band"]) == ("reviewer", "SE", "L1800"):
            r["ambang"] = "1.3"
    alt = t / "ambang.csv"
    with open(alt, "w", encoding="utf-8", newline="") as f:
        w = _csv.DictWriter(f, fieldnames=list(rr[0]))
        w.writeheader()
        w.writerows(rr)
    p2 = VP._workable("PIC", alt, "reviewer", ["SE MIDBAND_18"])
    if p2.vonis("SE MIDBAND_18", None, 1.3855) != rules.PASS or "1.5" in (ROOT / "core" / "ssh" / "vonis_profil.py").read_text(encoding="utf-8").split("BAND_WORKABLE")[0]:
        bad.append("PIC tidak dibaca dari berkas ambang Workable")
    # profil ketiga: satu CSV di folder → ikut
    (t / "vonis").mkdir()
    (t / "vonis" / "SEMB.csv").write_text("kpi,ambang\nSE MIDBAND_18,>1.3\n", encoding="utf-8")
    pr = VP.muat([b["kpi"] for b in baris if "kpi" in b], folder=t / "vonis")
    if [p.nama for p in pr] != ["laporan", "PIC", "SEMB"]:
        bad.append(f"profil: {[p.nama for p in pr]}")
    from openpyxl import Workbook
    wb = Workbook()
    draft.write_site_sheet(wb, "x", baris, [1, 2, 3], meta, profil=pr[1:])
    h3 = [c.value for c in wb["x"][5]]
    if "Vonis SEMB S1" not in h3 or wb["x"].cell(6 + [r[0] for r in [[b.get("kpi") or b.get("kategori")] for b in baris]].index("SE MIDBAND_18"),
                                                 h3.index("Vonis SEMB S1") + 1).value != "PASS":
        bad.append("kolom profil SEMB")
    cols, trows = RV.tabel_draf(baris, [1, 2, 3])
    if "Vonis PIC" not in cols or cols[-2:] != ["Vonis", "Catatan"]:
        bad.append(f"tabel UI: {cols[-4:]}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"CKG-0081 (contoh): SE MIDBAND_18 ≈1,36–1,40 → laporan NOT PASS (>1,5), PIC NOT PASS (>1,5); SE MIDBAND_21 "
                    f"≈1,42–1,47 → laporan NOT PASS (>1,7), PIC NOT PASS (>1,5); RANK2/QPSK/CQI PIC >20%/<50%/>7, KPI tanpa "
                    f"ambang PIC '-'; ringkasan {n} KPI×sektor PASS PIC/NOT PASS laporan; ambang PIC dibaca dari "
                    "workable_daily_ambang.csv; SEMB.csv → kolom Vonis SEMB") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G10.10", "CSV terpisah ASM 'temuan baru' (site, cell, LC, imbalance dB, tanggal) dari sheet ASM vs tracker")
def g_temuan_csv():
    import pandas as pd
    from core import arsip_kpi as A, hygiene_mentah as HM, kpi_trend as K, ssh_tracker as ST
    bad = []
    t = Path(tempfile.mkdtemp())
    for f in sorted(FX.glob("ZMG_Harian_*.csv")):
        A.ingest(f, t / "kpi", log=q)
    ssh = ST.read(ROOT / "tests" / "fixtures" / "f9" / "remaining_SSH_14oct_update2.xlsx")[0]
    sites = ["JAW-JB-CKR-1403", "JAW-JB-KWG-2022", "JAW-JB-KWG-1082", "JAW-JK-CKG-0379", "JAW-JK-CKG-0081"]
    fs, _ = HM.ekspor(t / "kpi", "2026-10-15", "2026-10-15", {s: "" for s in sites}, t / "o", log=q, cfg=K.Cfg(), ssh=ssh)
    csvs = [f for f in fs if f.suffix == ".csv"]
    if not csvs or csvs[0].name != "ASM_temuan_baru_2026-10-15.csv":
        bad.append(f"berkas: {[f.name for f in fs]}")
        d = pd.DataFrame()
    else:
        d = pd.read_csv(csvs[0], dtype=str, encoding="utf-8-sig")
        if list(d.columns) != HM.KOL_TEMUAN or set(d["Site"]) != {"JAW-JB-KWG-1082"} or len(d) != 1 \
                or d.iloc[0]["Local cell ID"] != "5" or abs(float(d.iloc[0]["ASM imbalance (dB)"]) - 7.0) > 0.05 \
                or d.iloc[0]["Tanggal"] != "2026-10-15" or "/LC" in d.iloc[0]["Cell Name"]:
            bad.append(f"isi: {d.to_dict('records')}")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"ASM_temuan_baru_2026-10-15.csv: {d.to_dict('records')} (CKR-1403/CKG-0379 = 06.x masih > 6, KWG-2022 = ASM "
                    "di detail → tidak ikut)") if not bad else ("FAIL", "; ".join(bad[:3]))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_inbox, g_5g_ta, g_asm_cell, g_alarm, g_kpi_trend, g_daftar_site, g_sebab_wn, g_asm_tracker, g_vonis_pic, g_temuan_csv]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
