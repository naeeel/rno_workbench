"""
core/hygiene_mentah.py — data hygiene MENTAH per cluster dari arsip KPI (state/kpi, source=PRS). Tanpa tkinter.

BUKAN Hygiene Report Excel format RNO: tanpa PASS/FAIL, tanpa ringkasan — kolom seperti hasil report PRS, ditambah
'Tower ID' dan 'Cluster' di depan. Satu Excel per cluster (cluster dari Submission Plan, cadangan siteref), hanya site
di plan/daftar (default satu workbook dengan kolom Cluster; opsi pecah per cluster). Sumber (template terjadwal, core/prs/scheduled.py HYGIENE + 4G_KPI_Hourly_Core):
    4G_TA       4G harian      L.RA.TA.UE.Index0–11      (4G_TA_Daily atau 4G_KPI_Daily — counter sama)
    4G_ASM_BH   4G_SEQ per jam L.CellSectorEQUIP.UL.RSSI.Avg.Ant0–7, jam = BH cell 4G yang sama (L.Traffic.User.Avg)
    4G_RSSI_BH  4G per jam     L.UL.Interference.Avg pada BH (L.Traffic.User.Avg, 4G_KPI_Hourly_Core)
    5G_TA       5G harian      N.RA.TA.UE.Index0–15
    5G_RSSI_BH  5G per jam     N.UL.NI.Avg pada BH (N.User.RRCConn.Avg)
BH per cell per hari = jam dengan user terbanyak; kolom bh_driver = counter penentunya. Arsip hourly umur > 30 hari
sudah diringkas ke BH oleh kompaksi (jam yang sama), jadi hasilnya tetap sama.
"""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

import pandas as pd

from core.runtime import DataTidakAda

TA4 = [f"L.RA.TA.UE.Index{i}" for i in range(12)]
TA5 = [f"N.RA.TA.UE.Index{i}" for i in range(16)]
ASM = [f"L.CellSectorEQUIP.UL.RSSI.Avg.Ant{i}" for i in range(8)]
DRV4, DRV5 = "L.Traffic.User.Avg", "N.User.RRCConn.Avg"
#: F10-5 MESIN HITUNG TUNGGAL: TA 4G/5G (Avg TA, % TA > X km, P90), ASM imbalance, NI 5G dihitung oleh core/kpi_trend
#: (salinan apa adanya RNO_KPI_Trend; rumus = RNO_KPI_Trend.exe). Rumus Average TA lama (rata_ta + bobot, F8-4) DIHAPUS —
#: bobot 'tengah' kpi_trend = titik tengah bin yang sama (4G 78…76830 m; 5G NR_Average TA Dhika 19,5…100815 m, Index13–15
#: tidak berbobot). Ambang & opsi dari Pengaturan app (kt_*) → Cfg.
def catatan_trend(cfg) -> list[tuple[str, str]]:
    from core import kpi_trend as K
    return [("Mesin hitung", f"RNO_KPI_Trend v{K.VERSION} (core/kpi_trend, salinan apa adanya; = RNO_KPI_Trend.exe)"),
            ("TA", f"bobot bin '{cfg.ta_weight}', % TA > {cfg.ta_far_km:g} km, P90 {'ya' if cfg.ta_p90 else 'tidak'}; "
                   "4G Index0–11 (1 TA = 78 m), 5G Index0–12 (NR_Average TA Dhika; Index13–15 tidak berbobot)"),
            ("ASM", f"imbalance = {cfg.asm_method} antar antena aktif (> {cfg.asm_ignore_below:g} dBm, ≠ 0, ≥ 2 antena); "
                    f"flag > {cfg.asm_thr:g} dB; nama cell dari 4G_TA/4G_RSSI tarikan yang sama (eNodeB Name + LocalCell ID)"),
            ("NI 5G", f"N.UL.NI.Avg rata-rata & maks jam per cell per hari; flag > {cfg.nr_ni_max:g} dBm"),
            ("Pengaturan", "kt_ta_bobot, kt_ta_jauh_km, kt_ta_p90, kt_asm_ambang, kt_asm_metode, kt_asm_abaikan, kt_nr_ni_max, "
                           "kt_rssi_max (tab Pengaturan)")]


def _csv_prs(df: pd.DataFrame, path: Path) -> None:
    """Frame arsip (nama kolom PRS) → CSV berformat hasil report PRS (kepala 'Date,'/'Start Time,', Integrity '%')."""
    d = df.drop(columns=[c for c in ("Tower ID", "Cluster", "bh_driver") if c in df.columns])
    for c, fmt in (("Date", "%Y-%m-%d"), ("Start Time", "%Y-%m-%d %H:%M")):
        if c in d:
            d[c] = pd.to_datetime(d[c]).dt.strftime(fmt)
    if "Integrity" in d:
        v = pd.to_numeric(d["Integrity"], errors="coerce")
        d["Integrity"] = [f"{x * 100:g}%" if pd.notna(x) and x <= 1 else ("" if pd.isna(x) else f"{x:g}%") for x in v]
    d.to_csv(path, index=False, encoding="utf-8")


def hitung_trend(data: dict[str, pd.DataFrame], cfg=None, log=print):
    """[F10-5] Satu mesin hitung: frame mentah arsip → CSV sementara (format hasil report PRS) → core.kpi_trend.process
    (persis jalur RNO_KPI_Trend.exe). → Result (tables: TA_4G_Cell, TA_5G_Cell, ASM_Cell, NR_NI_Daily_Cell, Harian_4G_Cell,
    Harian_5G_Cell, …) atau None bila tidak ada data. ASM: nama cell dari 4G_TA/4G_RSSI frame yang sama."""
    import shutil
    import tempfile
    from core import kpi_trend as K
    cfg = cfg or K.Cfg()
    tmp = Path(tempfile.mkdtemp(prefix="kt_"))
    try:
        paths = []
        for nama, df in data.items():
            if df is not None and len(df):
                p = tmp / f"{nama}.csv"
                _csv_prs(df, p)
                paths.append(str(p))
        if not paths:
            return None
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", RuntimeWarning)          # All-NaN slice (cell ASM tanpa antena aktif)
            return K.process(paths, cfg, log=lambda m: None)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def gabung_trend(data: dict[str, pd.DataFrame], R, cfg) -> dict[str, pd.DataFrame]:
    """Tempel hasil mesin hitung ke sheet mentah (kunci Date + Cell Name [+ SE ID]) + sheet hasil per cell."""
    from core import kpi_trend as K
    if R is None:
        return data
    T, out = R.tables, dict(data)
    far = K.KT.ta_far_col(cfg)
    for nama, tab in (("4G_TA", "TA_4G_Cell"), ("5G_TA", "TA_5G_Cell")):
        if nama in out and tab in T:
            m = T[tab][["Date", "Cell Name", "Sampel TA", "Avg TA (m)", far] + (["TA P90 (m)"] if cfg.ta_p90 else [])]
            d = out[nama].assign(_d=pd.to_datetime(out[nama]["Date"]).dt.strftime("%Y-%m-%d"))
            out[nama] = d.merge(m.rename(columns={"Date": "_d"}), on=["_d", "Cell Name"], how="left").drop(columns="_d")
    if "4G_ASM" in out and "ASM_Cell" in T:
        d = out["4G_ASM"].copy()
        peta = {}
        for nm in ("4G_TA", "4G_RSSI"):                     # nama cell dari tarikan yang sama (eNodeB Name + LocalCell ID)
            if nm in data and {"eNodeB Name", "LocalCell Id", "Cell Name"} <= set(data[nm].columns):
                for e, l, c in data[nm][["eNodeB Name", "LocalCell Id", "Cell Name"]].drop_duplicates().itertuples(index=False):
                    try:
                        peta[(str(e), str(int(float(l))))] = c
                    except (TypeError, ValueError):
                        pass

        def lc(x):
            try:
                return str(int(float(x)))
            except (TypeError, ValueError):
                return str(x)
        kl = d["Local cell ID"].map(lc) if "Local cell ID" in d else pd.Series("", index=d.index)
        d.insert(d.columns.get_loc("Local cell ID") + 1 if "Local cell ID" in d else 2, "Cell Name",
                 [peta.get((str(e), l)) or f"{str(e).split('#')[0]}/LC{l}" for e, l in zip(d["eNodeB Name"], kl)])
        d["_d"] = pd.to_datetime(d["Date"]).dt.strftime("%Y-%m-%d")
        d["_se"] = d["Sector equipment ID"].astype(str) if "Sector equipment ID" in d else "-"
        a = T["ASM_Cell"][["Date", "Cell Name", "SE ID", "# antena aktif", "ASM max (dBm)", "ASM imbalance (dB)"]]
        out["4G_ASM"] = d.merge(a.rename(columns={"Date": "_d", "SE ID": "_se"}), on=["_d", "Cell Name", "_se"], how="left") \
            .drop(columns=["_d", "_se"])
    for tab, nm in (("NR_NI_Daily_Cell", "5G_NI_Harian"), ("Harian_4G_Cell", "Harian_4G_Cell"),
                    ("Harian_5G_Cell", "Harian_5G_Cell")):
        if tab in T and len(T[tab]):
            out[nm] = T[tab].rename(columns={"Site": "Tower ID"})
    return out

RSSI4 = ["L.UL.Interference.Avg", "L.UL.Interference.Max", "L.UL.Interference.Min"]
HARIAN_BH = "harian (report DAY, bukan BH)"
RATA24 = "tanpa penentu BH (N.User.RRCConn.Avg tidak ada) - rata-rata 24 jam"

#: sheet → percobaan berurutan (tech, grain, counter, mode). mode: None = apa adanya (TA) · nama counter = BH di view yang
#: sama · "4G" = BH cell 4G · HARIAN_BH = cadangan nilai harian · RATA24 = cadangan rata-rata jam (tanpa counter user).
#: Tarikan nyata 14 Okt: 4G_ASM_RSSI = DAY (ASM + RSSI harian), RSSI 5G = per jam tanpa counter user.
SHEETS_BH = {
    "4G_TA": [("4G", "1d", TA4, None)],
    "4G_ASM_BH": [("4G_SEQ", "1h", ASM, "4G"), ("4G_SEQ", "1d", ASM, HARIAN_BH)],
    "4G_RSSI_BH": [("4G", "1h", RSSI4, DRV4), ("4G", "1d", RSSI4, HARIAN_BH)],
    "5G_TA": [("5G", "1d", TA5, None)],
    "5G_RSSI_BH": [("5G", "1h", ["N.UL.NI.Avg"], DRV5), ("5G", "1h", ["N.UL.NI.Avg"], RATA24),
                   ("5G", "1d", ["N.UL.NI.Avg"], HARIAN_BH)],
}
#: F8-5 (user 14 Okt): BH TIDAK diperlukan — RNO menerima data mentah sesuai grain tarikan (ZMG_Harian: 4G ASM/RSSI DAY,
#: 5G RSSI HOUR). Logika BH tetap ada (SHEETS_BH, aktif bila BH_AKTIF = True), default mati.
SHEETS_MENTAH = {
    "4G_TA": [("4G", "1d", TA4, None)],
    "4G_ASM": [("4G_SEQ", "1d", ASM, None)],
    "4G_RSSI": [("4G", "1d", RSSI4, None)],
    "5G_TA": [("5G", "1d", TA5, None)],
    "5G_RSSI": [("5G", "1h", ["N.UL.NI.Avg"], None)],
}
BH_AKTIF = False
SHEETS = SHEETS_MENTAH


def lembar() -> dict:
    """Definisi sheet aktif (mentah sesuai grain tarikan; BH hanya bila BH_AKTIF)."""
    return SHEETS_BH if BH_AKTIF else SHEETS_MENTAH
#: nama kolom identitas arsip → nama kolom hasil PRS
NAMA_PRS = {
    "4G": {"ne": "eNodeB Name", "mode": "Cell FDD TDD Indication", "cell": "Cell Name", "local_cell": "LocalCell Id",
           "ne_func": "eNodeB Function Name", "integrity": "Integrity"},
    "5G": {"ne": "gNodeB Name", "cell": "Cell Name", "local_cell": "NR Cell ID", "ne_func": "gNodeB Function Name",
           "integrity": "Integrity"},
    "4G_SEQ": {"ne": "eNodeB Name", "lc_id": "Local cell ID", "sector_equipment_id": "Sector equipment ID",
               "enodeb_id_configured_with_sector_equipment": "eNodeB ID Configured with Sector Equipment",
               "integrity": "Integrity"},
}


def _q(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


def nama_berkas(cluster: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(cluster)).strip("_") or "Tanpa_cluster"


def ambil(kpi_root, dari: str, sampai: str, sites: list[str], peta: pd.DataFrame | None = None,
          log=print) -> dict[str, pd.DataFrame]:
    """→ {sheet: DataFrame} (kolom: Tower ID, kolom PRS…, counter…, [bh_driver]); hanya tower di `sites`."""
    import duckdb
    from core import arsip_kpi as A
    out: dict[str, pd.DataFrame] = {}
    con = duckdb.connect()
    try:
        pk = peta if peta is not None else pd.DataFrame({"cell": pd.Series(dtype=str), "tower": pd.Series(dtype=str)})
        con.register("peta_df", pk[["cell", "tower"]].drop_duplicates("cell"))
        con.register("situs", pd.DataFrame({"tower": sorted(set(sites))}))
        ada: dict[tuple, list[str]] = {}

        def vw(tech, grain):
            if (tech, grain) not in ada:
                try:
                    ada[(tech, grain)] = A.view(con, kpi_root, tech, grain, f"v_{tech}_{grain}", "PRS")
                except FileNotFoundError:
                    ada[(tech, grain)] = []
            return f"v_{tech}_{grain}", ada[(tech, grain)]

        tgl = f"date >= DATE '{dari}' AND date <= DATE '{sampai}'"
        tgl_s = f"s.date >= DATE '{dari}' AND s.date <= DATE '{sampai}'"
        for nama, coba in lembar().items():
            alasan = []
            for tech, grain, cnt, mode in coba:
                v, kol = vw(tech, grain)
                pakai = [c for c in cnt if c in kol]
                if not pakai:
                    alasan.append(f"{tech} {grain} tanpa {cnt[0]}")
                    continue
                idk = [r[0] for r in con.execute(f"DESCRIBE SELECT * FROM {v}").fetchall()]
                ident = [c for c in NAMA_PRS[tech] if c in idk]
                if tech == "4G_SEQ":
                    # tower: tag #TOWER# di nama eNodeB; cadangan tower cell 4G (per jam atau harian) di eNodeB yang sama
                    v4 = next((x for x in (vw("4G", "1h"), vw("4G", "1d")) if x[1]), None)
                    ne_t = (f"(SELECT ne, ANY_VALUE(COALESCE(m.tower, p.site)) AS t4 FROM {v4[0]} p "
                            f"LEFT JOIN peta_df m ON m.cell = p.cell GROUP BY ne)") if v4 else                         "(SELECT NULL::VARCHAR AS ne, NULL::VARCHAR AS t4 WHERE false)"
                    base = f"SELECT COALESCE(s.site, n.t4) AS tower, s.* FROM {v} s LEFT JOIN {ne_t} n ON n.ne = s.ne WHERE {tgl_s}"
                else:
                    base = (f"SELECT COALESCE(m.tower, s.site) AS tower, s.* FROM {v} s LEFT JOIN peta_df m ON m.cell = s.cell "
                            f"WHERE {tgl_s}")
                base = f"SELECT b.* FROM ({base}) b JOIN situs USING (tower)"
                ti = ", ".join("t." + _q(c) for c in ident)
                tc = ", ".join("t." + _q(c) for c in pakai)
                if mode is None or mode == HARIAN_BH:
                    lab = "" if mode is None else f", '{HARIAN_BH}' AS bh_driver"
                    sql = f"SELECT t.tower, t.waktu, {ti}, {tc}{lab} FROM ({base}) t ORDER BY t.tower, t.ne, t.local_cell, t.waktu"
                elif mode == RATA24:
                    g = ", ".join(_q(c) for c in ident if c != "integrity")
                    agg = ", ".join(f"AVG({_q(c)}) AS {_q(c)}" for c in pakai)
                    sql = (f"SELECT tower, MIN(waktu) AS waktu, {g}, {agg}, COUNT(*) AS jam, '{RATA24}' AS bh_driver "
                           f"FROM ({base}) GROUP BY tower, date, {g} ORDER BY tower, ne, local_cell, waktu")
                elif mode == "4G":
                    v4h, k4h = vw("4G", "1h")
                    if DRV4 not in k4h:
                        alasan.append(f"BH butuh {DRV4} per jam (4G_KPI_Hourly_Core)")
                        continue
                    sql = (f"WITH t AS ({base}), b AS (SELECT ne, local_cell AS lc, date, arg_max(waktu, {_q(DRV4)}) AS bh, "
                           f"max({_q(DRV4)}) AS drv FROM {v4h} WHERE {tgl} AND {_q(DRV4)} IS NOT NULL "
                           f"GROUP BY ne, local_cell, date) "
                           f"SELECT t.tower, t.waktu, {ti}, {tc}, b.drv AS {_q(DRV4 + ' (cell 4G)')}, "
                           f"'{DRV4} (cell 4G)' AS bh_driver "
                           f"FROM t JOIN b ON b.ne = t.ne AND b.lc = CAST(t.lc_id AS VARCHAR) AND b.date = t.date "
                           f"AND b.bh = t.waktu ORDER BY t.tower, t.ne, t.local_cell, t.waktu")
                else:
                    if mode not in kol:
                        alasan.append(f"penentu BH {mode} tidak ada di {tech} {grain}")
                        continue
                    sql = (f"WITH t AS ({base}), b AS (SELECT ne, local_cell, date, arg_max(waktu, {_q(mode)}) AS bh "
                           f"FROM t WHERE {_q(mode)} IS NOT NULL GROUP BY ne, local_cell, date) "
                           f"SELECT t.tower, t.waktu, {ti}, {tc}, t.{_q(mode)}, '{mode}' AS bh_driver "
                           f"FROM t JOIN b ON b.ne = t.ne AND b.local_cell = t.local_cell AND b.date = t.date "
                           f"AND b.bh = t.waktu ORDER BY t.tower, t.ne, t.local_cell, t.waktu")
                df = con.execute(sql).df()
                waktu = "Date" if grain == "1d" or mode == RATA24 else "Start Time"
                if mode == RATA24:
                    df["waktu"] = pd.to_datetime(df["waktu"]).dt.normalize()
                df = df.rename(columns={"tower": "Tower ID", "waktu": waktu, **NAMA_PRS[tech]})
                out[nama] = df
                hilang = [c for c in cnt if c not in kol]
                log(f"hygiene mentah {nama}: {len(df):,} baris, {df['Tower ID'].nunique()} site · {tech} {grain}"
                    + (f" · {mode}" if mode in (HARIAN_BH, RATA24) else "")
                    + (f" (dilewati: {'; '.join(alasan)})" if alasan else "")
                    + (f" · counter belum ada: {', '.join(hilang)}" if hilang else ""))
                break
            else:
                log(f"hygiene mentah {nama}: belum ada di arsip ({'; '.join(alasan)})")
    finally:
        con.close()
    return out


KONTEKS = ["Priority Class", "KPI Status", "Hygiene Class"]
SUMBER_SITE = ["remaining SSH (Workable)", "daftar tab Tarik", "Submission Plan", "daftar manual"]


def konteks_workable(path) -> pd.DataFrame:
    """[F10-6] Workable terakhir (sheet Priority) → Site, Rank, Cluster, Priority Class, KPI Status, Hygiene Class urut Rank
    (= urutan Priority Workable). Kolom yang tidak ada → dilewati; berkas tidak terbaca → frame kosong."""
    kol = ["Site", "Rank", "Cluster"] + KONTEKS
    try:
        d = pd.read_excel(path, sheet_name="Priority")
    except (OSError, ValueError, KeyError):
        return pd.DataFrame(columns=kol)
    d = d[d["Site"].notna()] if "Site" in d else pd.DataFrame(columns=kol)
    if "Rank" in d:
        d = d.sort_values("Rank", kind="stable")
    return d[[c for c in kol if c in d.columns]].drop_duplicates("Site").reset_index(drop=True)


def daftar_site(sumber: str, workable: pd.DataFrame | None = None, ssh_remaining: pd.DataFrame | None = None,
                tarik: list[str] | None = None, plan: dict[str, str] | None = None,
                manual: list[str] | None = None) -> tuple[dict[str, str], str]:
    """[F10-6] {site: cluster} berurutan + keterangan sumber. Default 'remaining SSH (Workable)' = site di Workable terakhir
    (remaining SSH tracker aktif) urut Priority; tanpa Workable → remaining SSH tracker (urutan tracker)."""
    if sumber == SUMBER_SITE[0]:
        if workable is not None and len(workable):
            cl = workable["Cluster"] if "Cluster" in workable else pd.Series("", index=workable.index)
            return ({s: ("" if pd.isna(c) else str(c)) for s, c in zip(workable["Site"], cl)},
                    f"remaining SSH = Workable terakhir ({len(workable)} site, urut Priority)")
        if ssh_remaining is not None and len(ssh_remaining):
            k = "Site" if "Site" in ssh_remaining else "ID"
            cl = ssh_remaining.get("Cluster Name", pd.Series("", index=ssh_remaining.index))
            return ({str(s): ("" if pd.isna(c) else str(c)) for s, c in zip(ssh_remaining[k], cl)},
                    f"remaining SSH tracker aktif ({len(ssh_remaining)} site; Workable belum dihitung → urutan tracker)")
        return {}, "remaining SSH: Workable/SSH tracker belum ada"
    if sumber == SUMBER_SITE[2]:
        return dict(plan or {}), f"Submission Plan ({len(plan or {})} site)"
    if sumber == SUMBER_SITE[3]:
        return {s: "" for s in (manual or [])}, f"daftar manual ({len(manual or [])} site)"
    return {s: "" for s in (tarik or [])}, f"daftar tab Tarik ({len(tarik or [])} site)"


_WN_CACHE: dict = {}
WN_NAMA = {"4G": "LTE", "5G": "NR"}


def site_wholenet(wholenet_dir) -> dict[str, set] | None:
    """[F10-8] {'4G': {Tower ID}, '5G': {Tower ID}} dari whole-network LTE_/NR_Cell_WholeNetwork*.csv (tag #TOWER# di nama
    NE); di-cache per (berkas, mtime). None bila folder/berkas tidak ada (sebab tanpa data tidak bisa dipisah)."""
    if not wholenet_dir or not Path(wholenet_dir).is_dir():
        return None
    fs = sorted(f for f in Path(wholenet_dir).glob("*.csv") if re.match(r"(LTE|NR)_", f.name, re.I))
    if not fs:
        return None
    key = tuple((str(f), f.stat().st_mtime) for f in fs)
    if key not in _WN_CACHE:
        from core.prs import xml_builder as B
        out: dict[str, set] = {}
        for f in fs:
            try:
                e = B.load_export(f)
            except (ValueError, OSError):
                continue
            out.setdefault(e.tech, set()).update(e.index)
        _WN_CACHE.clear()
        _WN_CACHE[key] = out
    return _WN_CACHE[key] or None


def tech_sheet(nama: str) -> str:
    return "5G" if nama.startswith("5G") else "4G"


def pisah_tanpa(site: str, kosong: list[str], wn: dict[str, set] | None) -> tuple[list[str], list[str]]:
    """[F10-8] Sheet kosong → (tidak berlaku: site TIDAK punya tech itu di whole-network, kurang: punya tech tapi tidak ada di
    tarikan). Tanpa whole-network untuk tech itu → dianggap kurang."""
    tdk, kurang = [], []
    for s in kosong:
        t = tech_sheet(s)
        (tdk if wn and wn.get(t) and site not in wn[t] else kurang).append(s)
    return tdk, kurang


def sebab_tanpa(row: pd.Series, sheets: list[str], wn: dict[str, set] | None = None) -> str:
    """[F10-6/F10-8] Sebab site tanpa (sebagian) data: 'tidak punya 5G (tidak ada di whole-network NR)' (bukan data kurang) vs
    'punya 5G tapi tidak ada di tarikan (5G_TA, 5G_RSSI)' (data kurang); sama untuk 4G per sheet."""
    kosong = [s for s in sheets if row.get(s) == "tidak ada data"]
    if not kosong:
        return ""
    site = str(row.get("Tower ID", ""))
    tdk, kurang = pisah_tanpa(site, kosong, wn)
    bag = []
    for t in ("4G", "5G"):
        if [s for s in tdk if tech_sheet(s) == t]:
            bag.append(f"tidak punya {t} (tidak ada di whole-network {WN_NAMA[t]})")
    for t in ("4G", "5G"):
        ks = [s for s in kurang if tech_sheet(s) == t]
        if ks:
            bag.append(f"punya {t} tapi tidak ada di tarikan ({', '.join(ks)})" if wn and wn.get(t)
                       else f"tidak ada di tarikan ({', '.join(ks)}; whole-network {WN_NAMA[t]} tidak ada → tidak bisa dipisah)")
    return " · ".join(bag)


KOL_ASM_TRACKER = ["Tower ID", "Cluster", "Kode tracker", "ASM di Detail Hygiene", "Cell ASM > ambang (LC + nilai)",
                   "ASM maks (dB)", "Status"]
ST_MASIH, ST_NORMAL, ST_BARU = "masih > {a} dB", "sudah normal (kandidat tutup)", "tidak ada di tracker tapi > {a} dB (temuan baru)"
ST_DETAIL, ST_TANPA = "kode bukan 06.x, ASM disebut di detail tracker — masih > {a} dB", "06.x di tracker, data ASM hari ini tidak ada"


def asm_vs_tracker(asm: pd.DataFrame, ssh: pd.DataFrame | None, sites: list[str], cl: dict[str, str] | None = None,
                   ambang: float = 6.0) -> pd.DataFrame:
    """[F10-9] Site berkode Issue Subcategory 06.x (ASM) di SSH tracker vs hasil ASM > ambang hari itu (mesin kpi_trend).
    ssh: kolom 'Site' (Tower ID final) atau 'ID', 'Issue Subcategory', opsional 'Detail Hygiene'. Hanya site di `sites`.
    Status: masih > X dB · sudah normal (kandidat tutup) · tidak ada di tracker tapi > X dB (temuan baru); tambahan jujur:
    kode bukan 06.x tapi ASM disebut di detail tracker · 06.x tanpa data ASM hari ini (tidak bisa dinilai)."""
    cl = cl or {}
    a = f"{ambang:g}"
    kode, detail = {}, {}
    if ssh is not None and len(ssh):
        kunci = (ssh["Site"] if "Site" in ssh else ssh["ID"]).fillna("").astype(str)
        isu = ssh["Issue Subcategory"].fillna("").astype(str) if "Issue Subcategory" in ssh else pd.Series("", index=ssh.index)
        det = ssh["Detail Hygiene"].fillna("").astype(str) if "Detail Hygiene" in ssh else pd.Series("", index=ssh.index)
        for s, i, d in zip(kunci, isu, det):
            m = re.search(r"(?:^|_)(06\.\d+)\.?\s*([^_]*)", i)
            if m:
                pre = re.match(r"(Open|Closed)_", i)
                kode[s] = f"{pre.group(1) + ' ' if pre else ''}{m.group(1)} {m.group(2).strip()}".strip()
            dd = d.replace("_x000a_", "\n")                 # catatan bertanggal 'ASM 7-Oct: …' didahulukan
            md = re.search(r"(ASM\s+\d{1,2}[- ]?[A-Za-z]{3,4}\s*:[^/\n]*)", dd) or re.search(r"(ASM[^/\n_]*)", dd)
            if md:
                detail[s] = md.group(1).strip()[:120]
    v = pd.DataFrame(columns=["Tower ID", "Local cell ID", "Cell Name", "ASM imbalance (dB)"]) if asm is None else asm
    v = v.assign(_v=pd.to_numeric(v["ASM imbalance (dB)"], errors="coerce"))
    ada_asm = set(v["Tower ID"].astype(str))
    rows = []
    for s in sites:
        x = v[(v["Tower ID"].astype(str) == s) & (v["_v"] > ambang)]
        x = x.sort_values("_v", ascending=False).drop_duplicates(["Local cell ID"])
        sel = ", ".join(f"LC{int(float(lc)) if str(lc).replace('.', '', 1).isdigit() else lc} {val:.1f}"
                        for lc, val in zip(x["Local cell ID"], x["_v"]))
        k = kode.get(s)
        if k and len(x):
            st = ST_MASIH.format(a=a)
        elif k and s in ada_asm:
            st = ST_NORMAL
        elif k:
            st = ST_TANPA
        elif len(x):
            st = ST_DETAIL.format(a=a) if s in detail else ST_BARU.format(a=a)
        else:
            continue
        rows.append({"Tower ID": s, "Cluster": cl.get(s, ""), "Kode tracker": k or "", "ASM di Detail Hygiene": detail.get(s, ""),
                     "Cell ASM > ambang (LC + nilai)": sel, "ASM maks (dB)": round(float(x["_v"].max()), 1) if len(x) else None,
                     "Status": st})
    return pd.DataFrame(rows, columns=KOL_ASM_TRACKER)


KOL_TEMUAN = ["Site", "Cell Name", "Local cell ID", "ASM imbalance (dB)", "Tanggal"]


def temuan_baru(at: pd.DataFrame, asm: pd.DataFrame | None, ambang: float = 6.0) -> pd.DataFrame:
    """[F10-12] Daftar 'temuan baru' sheet ASM vs tracker per cell (site, cell, LC, imbalance dB, tanggal) — untuk tim
    hygiene. Satu baris per (site, LC, tanggal), nilai imbalance terbesar antar sector equipment."""
    if at is None or not len(at) or asm is None or not len(asm):
        return pd.DataFrame(columns=KOL_TEMUAN)
    situs = set(at.loc[at["Status"].astype(str).str.contains("temuan baru"), "Tower ID"].astype(str))
    v = asm[asm["Tower ID"].astype(str).isin(situs)].copy()
    v["_v"] = pd.to_numeric(v["ASM imbalance (dB)"], errors="coerce")
    v = v[v["_v"] > ambang]
    if v.empty:
        return pd.DataFrame(columns=KOL_TEMUAN)
    v["_d"] = pd.to_datetime(v["Date"]).dt.strftime("%Y-%m-%d")
    v["_lc"] = [str(int(float(x))) if str(x).replace(".", "", 1).isdigit() else str(x) for x in v["Local cell ID"]]
    v = v.sort_values("_v", ascending=False).drop_duplicates(["Tower ID", "_lc", "_d"])
    out = pd.DataFrame({"Site": v["Tower ID"], "Cell Name": v["Cell Name"], "Local cell ID": v["_lc"],
                        "ASM imbalance (dB)": v["_v"].round(2), "Tanggal": v["_d"]})
    return out.sort_values(["Site", "ASM imbalance (dB)"], ascending=[True, False]).reset_index(drop=True)


def ekspor(kpi_root, dari: str, sampai: str, site_cluster: dict[str, str], out_dir, peta: pd.DataFrame | None = None,
           log=print, pecah: bool = False, cfg=None, konteks: pd.DataFrame | None = None, wholenet=None,
           ssh: pd.DataFrame | None = None) -> tuple[list[Path], pd.DataFrame]:
    """site_cluster = {Tower ID: cluster} (urutan dict = urutan keluaran, mis. Priority Workable; '' → cluster siteref).
    F7-7: DEFAULT satu workbook (kolom Cluster); pecah=True → satu Excel per cluster. F10-5: TA/ASM/NI dihitung mesin tunggal
    core/kpi_trend (cfg dari Pengaturan). F10-6: konteks = Workable terakhir (Site + Priority Class, KPI Status, Hygiene
    Class) → kolom di tiap sheet. → (berkas, tabel site tanpa data per sheet + Sebab)."""
    if not site_cluster:
        raise DataTidakAda("daftar site kosong — muat Submission Plan atau isi daftar site di tab Tarik")
    cl_ref = {}
    if peta is not None and "cluster" in peta:
        cl_ref = peta.dropna(subset=["tower"]).drop_duplicates("tower").set_index("tower")["cluster"].to_dict()
    cl = {s: (c or cl_ref.get(s) or "Tanpa cluster") for s, c in site_cluster.items()}
    from core import kpi_trend as K
    cfg = cfg or K.Cfg()
    data = ambil(kpi_root, dari, sampai, list(cl), peta, log)
    if not data:
        raise DataTidakAda(f"arsip KPI belum punya data hygiene mentah untuk {dari}..{sampai} — jadwalkan template "
                           "ZMG_Harian (4G_TA, 4G_ASM, 4G_RSSI, 5G_TA, 5G_RSSI) dan masukkan hasilnya lewat inbox")
    mentah = list(data)
    data = gabung_trend(data, hitung_trend(data, cfg, log), cfg)
    urut = {s: i for i, s in enumerate(cl)}
    kx = konteks.drop_duplicates("Site").set_index("Site") if konteks is not None and len(konteks) else None
    for nm, df in list(data.items()):
        df.insert(1, "Cluster", df["Tower ID"].map(cl))
        if kx is not None:
            for j, k in enumerate(c for c in KONTEKS if c in kx.columns):
                df.insert(2 + j, k, df["Tower ID"].map(kx[k]))
        data[nm] = df.assign(_u=df["Tower ID"].map(urut)).sort_values("_u", kind="stable").drop(columns="_u") \
            .reset_index(drop=True)
    tanpa = pd.DataFrame([{"Tower ID": s, "Cluster": c,
                           **({k: kx[k].get(s) for k in KONTEKS if k in kx.columns} if kx is not None else {}),
                           **{nm: ("ada" if nm in data and (data[nm]["Tower ID"] == s).any() else "tidak ada data")
                              for nm in lembar()}} for s, c in cl.items()])
    wn = site_wholenet(wholenet)
    sh_ = list(lembar())
    if wn is not None:
        # whole-network bisa lebih tua dari tarikan (mis. 9 Okt vs 15 Okt: BKS-1220 belum ada) → site yang punya data
        # teknologi itu di tarikan hari ini tetap dianggap punya teknologi tsb (salinan — cache tidak diubah)
        wn = {k: set(v) for k, v in wn.items()}
        for t in [x for x in ("4G", "5G") if wn.get(x)]:
            wn[t] = set(wn[t]).union(*[set(data[n]["Tower ID"]) for n in data if n in sh_ and tech_sheet(n) == t])
        umur = sorted({datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y-%m-%d")
                       for f in Path(wholenet).glob("*.csv") if re.match(r"(LTE|NR)_", f.name, re.I)})
        log(f"hygiene mentah: punya 4G/5G dari whole-network ({', '.join(umur)}) + data tarikan hari ini")
    pis = [pisah_tanpa(s, [x for x in sh_ if tanpa.at[i, x] == "tidak ada data"], wn)
           for i, s in zip(tanpa.index, tanpa["Tower ID"])]
    # F10-8: hanya 'punya tech tapi tidak ada di tarikan' = data kurang; 'tidak punya 5G/4G' (whole-network) tidak dihitung
    tanpa["Tanpa data"] = [len(k) for _, k in pis]
    tanpa["Tidak berlaku"] = [", ".join(t) for t, _ in pis]
    tanpa["Sebab"] = tanpa.apply(lambda r: sebab_tanpa(r, sh_, wn), axis=1)
    if ssh is not None:                                # F10-9: ASM di SSH tracker (06.x) vs ASM > ambang hari itu
        at = asm_vs_tracker(data.get("4G_ASM"), ssh, list(cl), cl, cfg.asm_thr)
        if kx is not None:
            for j, k in enumerate(c for c in KONTEKS if c in kx.columns):
                at.insert(2 + j, k, at["Tower ID"].map(kx[k]))
        data["ASM vs tracker"] = at
        log(f"hygiene mentah ASM vs tracker: " + (" · ".join(f"{k}: {n}" for k, n in at["Status"].value_counts().items())
                                                   or "tidak ada site 06.x / ASM > ambang"))
    if wn is None:
        log("hygiene mentah: whole-network LTE/NR tidak ada — 'tidak punya 5G' vs 'tidak ada di tarikan' tidak bisa dipisah")
    log("hygiene mentah per sheet: " + " · ".join(f"{nm} {len(data[nm]):,} baris/{data[nm]['Tower ID'].nunique()} site"
                                                 if nm in data else f"{nm} 0" for nm in mentah + [n for n in data if n not in mentah]))
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    rentang = dari if dari == sampai else f"{dari}_{sampai}"
    files = []
    files_tb = []
    if "ASM vs tracker" in data:                      # F10-12: CSV terpisah 'temuan baru' (siap diteruskan ke tim hygiene)
        tb = temuan_baru(data["ASM vs tracker"], data.get("4G_ASM"), cfg.asm_thr)
        pt = out_dir / f"ASM_temuan_baru_{rentang}.csv"
        tb.to_csv(pt, index=False, encoding="utf-8-sig")
        files_tb = [pt]
        log(f"hygiene mentah: ASM temuan baru {len(tb)} cell di {tb['Site'].nunique()} site → {pt.name}")
    if not pecah:
        p = out_dir / f"Hygiene_Mentah_{rentang}.xlsx"
        n_cl = len(set(cl.values()))
        _tulis(p, data, tanpa[tanpa["Sebab"] != ""], f"{n_cl} cluster (kolom Cluster)", dari, sampai, cfg)
        n0 = int((tanpa["Tanpa data"] == len(lembar())).sum())
        log(f"hygiene mentah: {len(tanpa)} site / {n_cl} cluster, {sum(len(x) for x in data.values()):,} baris → {p.name}"
            + (f" · {n0} site tanpa data sama sekali" if n0 else ""))
        return [p] + files_tb, tanpa
    for c in sorted(set(cl.values())):
        p = out_dir / f"Hygiene_Mentah_{nama_berkas(c)}_{rentang}.xlsx"
        sh = {nm: df[df["Cluster"] == c] for nm, df in data.items()}
        t = tanpa[tanpa["Cluster"] == c]
        _tulis(p, sh, t[t["Sebab"] != ""], c, dari, sampai, cfg)
        files.append(p)
        n0 = int((t["Tanpa data"] == len(lembar())).sum())
        log(f"hygiene mentah {c}: {len(t)} site, {sum(len(x) for x in sh.values()):,} baris → {p.name}"
            + (f" · {n0} site tanpa data sama sekali" if n0 else ""))
    return files + files_tb, tanpa


def _tulis(path: Path, sheets: dict[str, pd.DataFrame], tanpa: pd.DataFrame, cluster: str, dari: str, sampai: str, cfg=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head_fill, head_font = PatternFill("solid", fgColor="1F3864"), Font(name="Arial", bold=True, color="FFFFFF", size=10)
    wb = Workbook()
    wb.remove(wb.active)
    for nm in list(lembar()) + [n for n in sheets if n not in lembar()]:
        df = sheets.get(nm)
        ws = wb.create_sheet(nm)
        if df is None:
            ws.append([f"{nm}: belum ada di arsip KPI untuk {dari}..{sampai}"])
            continue
        ws.append(list(df.columns))
        for c in ws[1]:
            c.fill, c.font = head_fill, head_font
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for row in df.itertuples(index=False):
            ws.append([None if (not isinstance(v, str) and pd.isna(v)) else
                       (v.to_pydatetime() if hasattr(v, "to_pydatetime") else v) for v in row])
        for i, c in enumerate(df.columns, 1):
            ws.column_dimensions[get_column_letter(i)].width = max(10, min(len(str(c)) + 2, 26))
        ws.freeze_panes = "C2"
        if len(df):
            ws.auto_filter.ref = ws.dimensions
    ws = wb.create_sheet("Site tanpa data")
    ws.append(list(tanpa.columns))
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
    for row in tanpa.itertuples(index=False):
        ws.append(list(row))
    ws.column_dimensions["A"].width = 18
    sm = wb.create_sheet("Source")
    for a, b in (("Cluster", cluster), ("Tanggal", f"{dari} s/d {sampai}"),
                 ("Isi", "data mentah dari arsip KPI (PRS) — tanpa PASS/FAIL; bukan Hygiene Report format RNO"),
                 ("Grain", "data mentah sesuai grain tarikan (ZMG_Harian: 4G_TA/4G_ASM/4G_RSSI/5G_TA harian, 5G_RSSI per jam)"
                           if not BH_AKTIF else "BH aktif"),
                 ("BH", "TIDAK aktif (F8-5)" if not BH_AKTIF else "per cell per hari = jam dengan user terbanyak; kolom bh_driver = penentunya "
                        f"({DRV4} untuk 4G RSSI, {DRV4} cell 4G yang sama untuk ASM, {DRV5} untuk 5G RSSI)"),
                 ("ASM vs tracker", "site berkode Issue Subcategory 06.x (ASM) di SSH tracker vs ASM imbalance > ambang hari "
                                    "itu (mesin kpi_trend): masih > X dB / sudah normal (kandidat tutup) / tidak ada di "
                                    "tracker tapi > X dB (temuan baru); 'kode bukan 06.x, ASM disebut di detail tracker' bila "
                                    "ASM hanya ada di Detail Hygiene"),
                 ("Site", "daftar site (default remaining SSH = Workable, urut Priority); cluster dari daftar, cadangan "
                          "siteref; kolom Priority Class / KPI Status / Hygiene Class dari Workable terakhir")) \
            + tuple(catatan_trend(cfg or __import__("core.kpi_trend", fromlist=["Cfg"]).Cfg())):
        sm.append([a, b])
    sm.column_dimensions["A"].width, sm.column_dimensions["B"].width = 12, 120
    wb.save(path)
