#!/usr/bin/env python3
"""tests/run_gates_f9.py — gerbang F9: Workable cell down (semua counter 0 & PRB.DL.Avail = 0) = HOLD (Avail) bukan NO DATA,
Avail dari CSV 4G_Workable_Daily (L.Cell.Unavail.Dur.Sys), sheet Source memuat rentang CSV & tanggal dinilai."""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
F9 = ROOT / "tests" / "fixtures" / "f9"
sys.path.insert(0, str(ROOT))
os.environ.setdefault("RNO_WORKBENCH_STATE", tempfile.mkdtemp())
R = []
q = lambda *a: None  # noqa: E731
TGL = "2026-10-13"
ACUAN = F9 / "Workable_Remaining_SSH_2026-10-13_PRS_fixCellDown.xlsx"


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


def workable(csv_files, pengecualian=None, n_av=3, tgl=TGL):
    """Alur tab Workable (sumber PRS, remaining SSH): CSV → cell down → run_remaining → riwayat → TDD → label engineering."""
    import pandas as pd
    from core import ssh_tracker as ST, workable_daily as WD, workable_prs as WP
    semua = WP.baca(csv_files, None, log=q)
    TGL_ = tgl
    t1 = pd.Timestamp(TGL_)
    h1 = semua[semua["date"] == t1]
    jendela = semua[(semua["date"] > t1 - pd.Timedelta(days=n_av)) & (semua["date"] <= t1)]
    kecuali = WP.pengecualian_band() if pengecualian is None else pengecualian
    cd = WP.ringkas_cell_down(h1, jendela, TGL_, kecuali)
    cd["pengecualian"] = kecuali
    av = WP.avail_long(semua)
    snap = pd.read_parquet(F9 / "tracker_2026-10-14_subset.parquet")
    ssh, _ = ST.read(F9 / "remaining_SSH_14oct_update2.xlsx")
    with WD.aturan(per_band=True, profil="reviewer", avail=True, hari=n_av):
        pb = WP.per_band(h1, log=q)
        h, pb2, _ = WD.run_remaining(Path(tempfile.mkdtemp()) / "k", ssh, TGL_, snap, log=q, per_band=pb,
                                     avail=av if len(av) else None, cell_down=cd)
        amb = WD.load_ambang(avail=False)

        def status_hari(d):
            with WD.aturan(avail=False):
                dd = semua[semua["date"] == pd.Timestamp(d)]
                if dd.empty:
                    return None
                return WD.nilai_site(WP.per_band(dd[dd["site"].isin(set(h["Site"]))], log=q), amb) \
                    .set_index("Site")["Status"].astype(str).to_dict()
        h = WD.riwayat_status(h, TGL_, status_hari)
        h = WP.tdd_sensitif(h1, h, avail=av if len(av) else None, tanggal=TGL_)
    return WD.engineering(h).set_index("Site"), cd, h


TAMBAHAN_F94 = {"JAW-JB-CKR-8573", "JAW-JB-KWG-1940", "JAW-JB-CKR-1384"}   # cell down hanya H-2/H-3 (11–12 Okt)


@gate("G9.1", "Cell down H-1..H-3 (Integrity terisi, semua counter 0, PRB.DL.Avail 0) → HOLD (Avail), bukan NO DATA; "
              "= acuan fixCellDown 13 Okt + 3 site H-2/H-3 (F9-4)")
def g_cell_down():
    import pandas as pd
    from core import workable_daily as WD, workable_prs as WP
    bad = []
    fs = sorted(F9.glob("4G_Workable_Daily_IP*.csv"))
    e, cd, h = workable(fs, pengecualian={})
    ref = pd.read_excel(ACUAN, sheet_name="Priority").set_index("Site")
    kcd = WD.kol_cell_down(3)
    if kcd not in e.columns or "Cell down H-1" in e.columns:
        bad.append(f"kolom {kcd} tidak ada / kolom lama masih ada")
    # F9-4: 3 site tambahan (cell down hanya H-2/H-3) → HOLD (Avail); site lain = acuan. Kolom yang ikut override dibanding
    # hanya pada site non-tambahan; PASS streak / TDD-sensitive / H-1 / profil = status sebelum override → semua site = acuan.
    lain = ref.index.difference(sorted(TAMBAHAN_F94))
    pasang = [("KPI Status", "KPI Status", lain), ("Priority Class", "Priority Class", lain),
              ("Cell down hari", "Cell down hari (11–13 Okt)", lain),
              ("KPI Status band aktif", "KPI Status band aktif", lain), ("SE HB TDD-sensitive", "SE HB TDD-sensitive", ref.index),
              ("PASS streak", "PASS streak", ref.index),
              ("KPI Status H-1", "KPI Status H-1", ref.index[~ref["KPI Status"].eq("HOLD (Avail)")]),
              ("Status (spesifikasi 8 Okt)", "Status (spesifikasi 8 Okt)", ref.index)]
    teks = lambda s: s.astype(object).where(s.notna(), "").astype(str).str.replace(r"\.0$", "", regex=True)  # noqa: E731
    if set(e.index) != set(ref.index):
        bad.append(f"site beda: {sorted(set(e.index) ^ set(ref.index))[:5]}")
    for a, b, idx in pasang:
        x, y = teks(e[a].reindex(idx)), teks(ref[b].reindex(idx))
        if (x != y).any():
            bad.append(f"{a}: {int((x != y).sum())} site beda (mis. {list(x[x != y].index[:3])})")
    # Avail: site cell down → 'N · cell down H-x[, …] (PRB.Avail=0)'; lainnya = acuan
    av_ref, av_e = teks(ref["Avail"]), teks(e["Avail"])
    for s in ref.index:
        v = av_e[s]
        harap = av_ref[s] if not (av_ref[s].startswith("N · cell down") or s in TAMBAHAN_F94) else None
        if (harap is not None and v != harap) or (harap is None and not (v.startswith("N · cell down H-") and v.endswith(
                "(PRB.Avail=0)"))):
            bad.append(f"Avail {s}: {v}")
            break
    # Kolom 'Cell down H-1..H-3': bagian @H-1 = kolom acuan 'Cell down H-1' (band k/n)
    for s in ref.index:
        v = e.at[s, kcd]
        h1 = ", ".join(sorted((p.replace(" @H-1", "") for p in str(v).split(", ") if p.endswith("@H-1")),
                              key=lambda p: int(p.split(" ")[0][1:]))) if pd.notna(v) else ""
        r1 = ref.at[s, "Cell down H-1 (PRB.Avail=0, semua counter 0)"]
        r1 = ", ".join(sorted(str(r1).split(", "), key=lambda p: int(p.split(" ")[0][1:]))) if pd.notna(r1) else ""
        if h1 != r1 or (s in TAMBAHAN_F94) != (pd.notna(v) and not h1):
            bad.append(f"{kcd} {s}: {v!r} vs acuan H-1 {r1!r}")
            break
    # F9-7: KPI Status H-1 = penilaian KPI hari itu saja → site cell down: H-1 = status sebelum override (tambahan: acuan)
    for s in TAMBAHAN_F94:
        if e.at[s, "KPI Status H-1"] != ref.at[s, "KPI Status"] or "2/3 hari" not in str(e.at[s, "Cell down hari"]):
            bad.append(f"{s}: H-1 {e.at[s, 'KPI Status H-1']} hari {e.at[s, 'Cell down hari']}")
    if e[[f"KPI Status H-{i}" for i in (1, 2, 3)]].eq("HOLD (Avail)").any().any():
        bad.append("HOLD (Avail) muncul di KPI Status H-1..H-3")
    if e.at["JAW-JB-CKR-8573", kcd] != "L2300 1/3 @H-2, L2300 1/3 @H-3":
        bad.append(f"CKR-8573: {e.at['JAW-JB-CKR-8573', kcd]!r}")
    # Failed KPI: acuan menghitung selisih dari SE yang sudah dibulatkan (KWG-2080 22,5% vs 22,4% app) → banding tanpa angka %
    norm = lambda s: teks(s).str.replace(r"below [\d.]+%", "below ?", regex=True)  # noqa: E731
    fk = norm(e["Failed KPI (value vs threshold)"].reindex(ref.index)) != norm(ref["Failed KPI (value vs threshold)"])
    if fk.any():
        bad.append(f"Failed KPI: {list(fk[fk].index[:3])}")
    mk = teks(e["Missing KPI"].reindex(ref.index)) != teks(ref["Missing KPI"])
    if mk.any() or e.at["JAW-JB-KWG-0065", "Catatan"] != "tidak ada di CSV PRS — cek objek NE" \
            or e.at["JAW-JB-KWG-0065", "KPI Status"] != "NO DATA" or e["Catatan"].notna().sum() != 1:
        bad.append(f"NO DATA KWG-0065 / Missing KPI: {list(mk[mk].index[:4])}")
    n_hold = int((e["KPI Status"] == "HOLD (Avail)").sum())
    n_nd = int((e["KPI Status"] == "NO DATA").sum())
    rc = pd.read_excel(ACUAN, sheet_name="Cell down")
    sh = cd["sheet"][cd["sheet"]["Site"].isin(set(e.index))]
    kunci = ["Site", "Band", "Cell Name", "Tanggal semua counter = 0", "Jumlah hari (dari 3)"]
    a_ = set(map(tuple, sh[kunci].astype(str).values))
    b_ = set(map(tuple, rc[kunci].astype(str).values))
    if a_ != b_:
        bad.append(f"sheet Cell down: {len(a_)} vs {len(b_)} baris")
    # pengecualian band: TGR-0090 L2300 (satu-satunya band mati) → tidak HOLD, band tidak dinilai
    e2, cd2, _ = workable(fs, pengecualian={("JAW-BT-TGR-0090", "L2300"): "uji"})
    if e2.at["JAW-BT-TGR-0090", "KPI Status"] == "HOLD (Avail)" or "JAW-BT-TGR-0090" in cd2["site"] \
            or "L2300" in str(e2.at["JAW-BT-TGR-0090", "Band"]):
        bad.append(f"pengecualian band: {e2.at['JAW-BT-TGR-0090', 'KPI Status']} {e2.at['JAW-BT-TGR-0090', 'Band']}")
    if WP.pengecualian_band() != {}:
        bad.append("data/workable_band_pengecualian.csv harus kosong secara default")
    pc = e["Priority Class"].value_counts().to_dict()
    tamb = sorted(s for s in e.index[e["KPI Status"] == "HOLD (Avail)"] if ref.at[s, "KPI Status"] != "HOLD (Avail)")
    if set(tamb) != TAMBAHAN_F94:
        bad.append(f"site HOLD tambahan {tamb}")
    asal = {s: f"{ref.at[s, 'KPI Status']}/{str(ref.at[s, 'Priority Class'])[:2]}" for s in tamb}
    return ("PASS", f"CSV 11–13 Okt IP69+IP197: {n_hold} site HOLD (Avail) (cell down H-1..H-3; acuan H-1 saja 14, tambahan "
                    f"{asal}), {n_nd} NO DATA (KWG-0065); site lain = acuan (KPI Status, Priority, Avail, cell down @H-1, band "
                    f"aktif); PASS streak/TDD/profil = acuan untuk semua site; sheet Cell down {len(a_)} cell = acuan; "
                    f"Priority {pc}; pengecualian band TGR-0090 L2300 → tidak HOLD") \
        if not bad and (n_hold, n_nd) == (17, 1) else \
        ("FAIL", "; ".join(bad[:4]) or f"HOLD (Avail) {n_hold}, NO DATA {n_nd}")


def _csv_unavail(dst_dir, ubah=None, lock=(), integ=None):
    """Salinan CSV fixture 11–13 Okt + kolom L.Cell.Unavail.Dur.Sys(s): 0 untuk cell hidup, 86400 untuk cell down (sistem);
    ubah = {(site, band kode, tanggal): detik} untuk cell hidup tertentu; lock = site yang cell down-nya Unavail 0 (lock
    manual); integ = {site: '95'} → kolom Integrity baris site itu."""
    import csv as _csv
    import re as _re
    ubah = ubah or {}
    out = []
    for f in sorted(F9.glob("4G_Workable_Daily_IP*.csv")):
        lines = f.read_text(encoding="utf-8-sig").splitlines()
        i = next(k for k, l in enumerate(lines) if l.startswith("Date,"))
        kep = next(_csv.reader([lines[i]]))
        ip = kep.index("L.ChMeas.PRB.DL.Avail")
        ii = kep.index("Integrity") if "Integrity" in kep else None
        baru = lines[:i] + [lines[i] + ",L.Cell.Unavail.Dur.Sys(s)"]
        for l in lines[i + 1:]:
            r = next(_csv.reader([l])) if l else []
            if not r or not _re.match(r"\d{4}-", r[0]):
                baru.append(l)
                continue
            m = _re.search(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})#", r[1])
            kode = (_re.match(r"^[A-Z0-9]{2}4G(\d\d)", r[3]) or [None, None])[1]
            nol = all(x.strip() in ("0", "0.0") for x in r[7:]) and r[ip].strip() in ("0", "0.0")
            st = m.group(1) if m else ""
            u = (0 if st in lock else 86400) if nol else ubah.get((st, kode, r[0][:10]), 0)
            if integ and st in integ and ii is not None:
                r[ii] = str(integ[st]) + ("%" if r[ii].strip().endswith("%") else "")
                l = ",".join(f'"{x}"' if "," in x else x for x in r)
            baru.append(l + f",{u}")
        dst = Path(dst_dir) / f.name
        dst.write_text(chr(10).join(baru) + chr(10), encoding="utf-8")
        out.append(dst)
    return out


@gate("G9.2", "Avail dari CSV 4G_Workable_Daily (L.Cell.Unavail.Dur.Sys) per band per hari + ke arsip; cell down tetap terdeteksi")
def g_avail_csv():
    import duckdb
    import pandas as pd
    from core import arsip_kpi as A, workable_daily as WD, workable_prs as WP
    bad = []
    t = Path(tempfile.mkdtemp())
    e0, _, _ = workable(sorted(F9.glob("4G_Workable_Daily_IP*.csv")), pengecualian={})
    site_uji = next(s for s in e0.index if e0.at[s, "KPI Status"] == "PASS" and pd.notna(e0.at[s, "SE L1800"])
                    and pd.isna(e0.at[s, WD.kol_cell_down(3)]))
    fs = _csv_unavail(t, {(site_uji, "18", "2026-10-12"): 3600})          # L1800 95,8% di H-2
    e, cd, h = workable(fs, pengecualian={})
    lengkap = e[e[WD.kol_cell_down(3)].isna() & e["KPI Status"].ne("NO DATA")]
    n_y = int(lengkap["Avail"].eq("Y (3/3 hari)").sum())
    if site_uji in e.index:
        if e.at[site_uji, "KPI Status"] != "HOLD (Avail)" or not str(e.at[site_uji, "Avail"]).startswith("N") \
                or "Avail L1800 95.8% H-2" not in str(e.at[site_uji, "Failed KPI (value vs threshold)"]):
            bad.append(f"{site_uji}: {e.at[site_uji, 'KPI Status']} {e.at[site_uji, 'Avail']}")
    else:
        bad.append(f"{site_uji} tidak ada di hasil")
    n_cd = int(e["Avail"].astype(str).str.startswith("N · cell down H-").sum())
    if n_y < 0.8 * len(lengkap) or n_cd != 17:
        bad.append(f"Avail Y 3/3 {n_y}/{len(lengkap)} site lengkap, cell down {n_cd} (harus 17 — Unavail tidak menggantikan deteksi)")
    # arsip: ingest CSV ber-Unavail → avail_hari dari arsip = avail_long dari CSV
    for f in fs:
        A.ingest_csv(f, t / "kpi", log=q)
    a_csv = WP.avail_long(WP.baca(fs, None, log=q)).set_index(["site", "band", "date"])
    a_ars = WD.avail_hari(TGL, 3, kpi_root=t / "kpi").set_index(["site", "band", "date"])
    j = a_csv.join(a_ars, lsuffix="_c", rsuffix="_a", how="outer")
    if j.isna().any().any() or (j["up_s_c"] != j["up_s_a"]).any() or (j["periode_s_c"] != j["periode_s_a"]).any():
        bad.append(f"arsip ≠ CSV ({len(a_csv)} vs {len(a_ars)} site×band×hari)")
    con = duckdb.connect()
    cnt = A.view(con, t / "kpi", "4G", "1d", "v", "PRS")
    con.close()
    if WP.UNAVAIL not in cnt:
        bad.append("kolom Unavail tidak masuk arsip")
    # CSV tanpa kolom Unavail → arsip jadi cadangan (Avail tetap terisi)
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "F9-2: simpan ke arsip" not in ui or "F9-2: juga ke arsip KPI" not in ui:
        bad.append("UI tidak menyimpan CSV Workable ke arsip")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"CSV 3 hari + L.Cell.Unavail.Dur.Sys: Avail 'Y (3/3 hari)' untuk {n_y}/{len(lengkap)} site lengkap tanpa cell "
                    f"down; {site_uji} L1800 95,8% H-2 → HOLD (Avail); cell down tetap 17 site (Unavail tidak menangkap lock "
                    f"manual); arsip (source=PRS, 4G 1d) = CSV untuk {len(a_csv)} site×band×hari; UI menyimpan CSV ke arsip") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G9.4", "Avail dari Unavail.Dur.Sys vs deteksi cell down per site: beda status + sebab (lock manual / sistem / integrity < 100%)")
def g_banding():
    import pandas as pd
    from core import workable_prs as WP
    bad = []
    t = Path(tempfile.mkdtemp())
    e0, _, _ = workable(sorted(F9.glob("4G_Workable_Daily_IP*.csv")), pengecualian={})
    k = "Cell down H-1..H-3"
    pas = [s for s in e0.index if e0.at[s, "KPI Status"] == "PASS" and pd.notna(e0.at[s, "SE L1800"]) and pd.isna(e0.at[s, k])]
    s_sys, s_int, s_lock = pas[0], pas[1], "JAW-JB-KWG-1082"
    # template lama (tanpa Unavail) → banding dilewati
    lama = WP.banding_avail(WP.baca(sorted(F9.glob("4G_Workable_Daily_IP*.csv")), None, log=q), TGL)
    if lama["ada"]:
        bad.append("CSV tanpa Unavail tetap dibanding")
    fs = _csv_unavail(t, {(s_sys, "18", "2026-10-12"): 3600, (s_int, "18", "2026-10-13"): 7200}, lock={s_lock},
                      integ={s_int: "95"})
    bd = WP.banding_avail(WP.baca(fs, None, log=q), TGL, 99.0, {})
    sh = bd["sheet"].set_index("Site")
    harap = {s_lock: WP.SEBAB_SYS0, s_sys: "sistem (gangguan sebagian hari)",
             s_int: "sistem (gangguan sebagian hari) + integrity < 100%"}
    if not bd["ada"] or set(sh.index) != set(harap):
        bad.append(f"site beda {sorted(sh.index)} (harap {sorted(harap)})")
    else:
        for s, sb in harap.items():
            if sh.at[s, "Sebab"] != sb:
                bad.append(f"{s}: {sh.at[s, 'Sebab']}")
        if sh.at[s_lock, "Status Avail (Unavail.Dur.Sys)"] != "Y" or sh.at[s_lock, "Status cell down"] != "ya" \
                or sh.at[s_lock, "Unavail.Dur.Sys cell down (s)"] != "0" or "L850 2/3 @H-1" not in str(sh.at[s_lock, "Cell down (band k/n @H-x)"]):
            bad.append(f"lock {s_lock}: {sh.loc[s_lock].to_dict()}")
        if "L1800 95.8% H-2" not in str(sh.at[s_sys, "Avail < ambang (band hari)"]) or sh.at[s_int, "Integrity min"] != "95%":
            bad.append(f"sistem/integrity: {sh.at[s_sys, 'Avail < ambang (band hari)']} {sh.at[s_int, 'Integrity min']}")
    n_cd_sama = bd["n_sama"]
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "WP.banding_avail(jendela" not in ui or '"Avail vs cell down"' not in ui:
        bad.append("UI tidak memanggil banding_avail / sheet 'Avail vs cell down'")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"template lama → dilewati; sintetis 11–13 Okt: {n_cd_sama}/{bd['n_site']} site sama, beda {bd['sebab']} "
                    f"({s_lock} cell down + Unavail 0 → lock manual; {s_sys} L1800 95,8% H-2 tanpa cell down → sistem; {s_int} "
                    "+ Integrity 95%); UI: log + sheet 'Avail vs cell down'") if not bad else ("FAIL", "; ".join(bad[:4]))


@gate("G9.3", "Sheet Source: rentang tanggal di CSV (11–13 Okt) dan tanggal yang dinilai (13 Okt), per berkas")
def g_source():
    from core import workable_prs as WP
    bad = []
    fs = sorted(F9.glob("4G_Workable_Daily_IP*.csv"))
    semua = WP.baca(fs, None, log=q)
    h1 = WP.baca(fs, TGL, log=q)
    src = dict(WP.ringkas(h1, WP.per_band(h1, log=q), TGL, 0.66, semua=semua))
    s = src.get("Source", "")
    if "rentang CSV 2026-10-11 s/d 2026-10-13" not in s or "dinilai H-1 = 2026-10-13" not in s or "tanggal 2026-10-13 (Day)" in s:
        bad.append(f"Source: {s[:120]}")
    dc = src.get("Data CSV", "")
    if dc.count("2026-10-11 s/d 2026-10-13 (3 hari)") != 2 or "IP69" not in dc or "IP197" not in dc:
        bad.append(f"Data CSV: {dc[:160]}")
    src1 = dict(WP.ringkas(h1, WP.per_band(h1, log=q), TGL, 0.66))
    if "rentang CSV 2026-10-13 · dinilai H-1 = 2026-10-13" not in src1.get("Source", ""):
        bad.append(f"tanpa semua: {src1.get('Source', '')[:100]}")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if 'WP.ringkas(df_prs, pb_prs, v["tanggal"], tdd, semua=df_semua)' not in ui:
        bad.append("UI tidak meneruskan semua tanggal CSV ke Source")
    return ("PASS", f"Source: '{s[:95]}…'; Data CSV per berkas: 2 berkas × 2026-10-11 s/d 2026-10-13 (3 hari)") \
        if not bad else ("FAIL", "; ".join(bad))


@gate("G9.5", "Data nyata 13–15 Okt (template Unavail): H-1 = KPI saja, Pola site-wide vs per band, calon pengecualian lock manual "
              "(tidak ditulis)")
def g_nyata():
    import pandas as pd
    from core import workable_prs as WP
    bad = []
    fs = sorted((F9 / "real_1315").glob("4G_Workable_Daily_IP*.csv"))
    tg = "2026-10-15"
    peng = ROOT / "data" / "workable_band_pengecualian.csv"
    isi0 = peng.read_bytes()
    e, cd, h = workable(fs, pengecualian={}, tgl=tg)
    kcd = "Cell down H-1..H-3"
    s = "JAW-JK-CKG-0173"                                   # cell down hanya H-3 (13 Okt)
    if s not in e.index or "@H-3" not in str(e.at[s, kcd]) or "@H-1" in str(e.at[s, kcd])             or e.at[s, "KPI Status"] != "HOLD (Avail)"             or e.at[s, "KPI Status H-1"] not in ("PASS", "MARGINAL", "FAIL", "HOLD (QPSK)"):
        bad.append(f"{s}: {e.at[s, kcd] if s in e.index else '-'} · {e.at[s, 'KPI Status'] if s in e.index else ''} · "
                   f"H-1 {e.at[s, 'KPI Status H-1'] if s in e.index else ''}")
    if e[[f"KPI Status H-{i}" for i in (1, 2, 3)]].eq("HOLD (Avail)").any().any():
        bad.append("HOLD (Avail) di KPI Status H-x")
    semua = WP.baca(fs, None, log=q)
    bd = WP.banding_avail(semua, tg, 99.0, {})
    sh = bd["sheet"].set_index("Site")
    if "Pola" not in sh.columns or not str(sh.at["JAW-BT-TGR-8593", "Pola"]).startswith("site-wide (power/TX) @H-1")             or sh.at["JAW-JB-CBN-3786", "Pola"] != "per band/cell" or sh.at["JAW-JB-KWG-2080", "Pola"] != "per band/cell":
        bad.append(f"Pola: {sh['Pola'].to_dict() if 'Pola' in sh else '-'}")
    lk = bd["lock"]
    baris = WP.baris_pengecualian(lk)
    p7 = set(map(tuple, lk[lk["persisten"]][["site", "band"]].values))
    harap = {("JAW-BT-TGR-0090", "L2300"), ("JAW-BT-TGR-8667", "L2300"), ("JAW-JB-CBI-0269", "L2300"),
             ("JAW-JB-CKR-1658", "L2300"), ("JAW-JB-KWG-1013", "L850"), ("JAW-JB-KWG-1013", "L2300"), ("JAW-JB-KWG-2080", "L2300")}
    if p7 != harap or not baris or not all(len(next(__import__("csv").reader([b]))) == 3 for b in baris):
        bad.append(f"lock persisten {sorted(p7)}; {len(baris)} baris")
    if peng.read_bytes() != isi0:
        bad.append("workable_band_pengecualian.csv berubah (tidak boleh ditulis otomatis)")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "WP.baris_pengecualian(lk)" not in ui or "Unavail.Sys = 0 → pengecualian?" not in ui:
        bad.append("UI: ringkasan lock manual di Source tidak ada")
    n_sw = int(sh["Pola"].str.startswith("site-wide").sum())
    return ("PASS", f"{s}: cell down @H-3 saja → KPI Status HOLD (Avail), H-1 {e.at[s, 'KPI Status H-1']}; tidak ada HOLD (Avail) "
                    f"di H-1..H-3; banding {bd['n_sama']}/{bd['n_site']} sama, Pola site-wide {n_sw}/{len(sh)} (TGR-8593 "
                    f"{sh.at['JAW-BT-TGR-8593', 'Pola']}); lock manual {len(lk)} band ({len(p7)} persisten) → {len(baris)} baris "
                    "site,band,alasan di Source; pengecualian.csv tidak berubah") if not bad else ("FAIL", "; ".join(bad[:4]))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_cell_down, g_avail_csv, g_source, g_banding, g_nyata]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
