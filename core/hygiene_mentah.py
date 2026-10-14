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
from pathlib import Path

import pandas as pd

from core.runtime import DataTidakAda

TA4 = [f"L.RA.TA.UE.Index{i}" for i in range(12)]
TA5 = [f"N.RA.TA.UE.Index{i}" for i in range(16)]
ASM = [f"L.CellSectorEQUIP.UL.RSSI.Avg.Ant{i}" for i in range(8)]
DRV4, DRV5 = "L.Traffic.User.Avg", "N.User.RRCConn.Avg"
#: F8-4 Average TA (m) = Σ(bobot_i × Index_i) / Σ Index_i (bin yang berbobot saja).
#: 4G: titik tengah bin LTE Index0–11 (keputusan user 14 Okt).
TA4_BOBOT = [78, 195, 390, 780, 1482, 2730, 5070, 10530, 22230, 41730, 65130, 76830]
#: 5G: bobot NR dari user counter "NR_Average TA" (template 5G_TA_Dhika) Index0–12; Index13–15 tidak ada di definisi mana pun
#: → tidak ikut dirata-rata, kolom mentahnya tetap tampil (dicatat di Source). "Average_TA (m)" di 5G_TA_ZMG memakai bobot
#: LTE untuk counter NR → SALAH, tidak ditiru.
TA5_BOBOT = [19.5, 78, 195, 390, 741, 1365, 2535, 5265, 11115, 22815, 44265, 79365, 100815]
CATATAN_TA = [
    ("Average TA 4G", "Σ(bobot×L.RA.TA.UE.Index_i)/ΣIndex_i, i = 0–11, bobot = titik tengah bin LTE (m): "
                      + "; ".join(f"{b:g}" for b in TA4_BOBOT)),
    ("Average TA 5G", "Σ(bobot×N.RA.TA.UE.Index_i)/ΣIndex_i, i = 0–12, bobot NR dari user counter 'NR_Average TA' "
                      "(5G_TA_Dhika) (m): " + "; ".join(f"{b:g}" for b in TA5_BOBOT)
                      + ". Index13–15 tidak ada di definisi mana pun → ditampilkan apa adanya, tidak ikut dirata-rata"),
    ("Catatan TA", "'Average_TA (m)' di template 5G_TA_ZMG memakai bobot LTE untuk counter NR → salah, tidak ditiru"),
]


def rata_ta(df: pd.DataFrame, prefix: str, bobot: list[float]) -> pd.Series:
    """Average TA (m) per baris dari kolom <prefix>0..n (NaN bila Σ bin berbobot = 0 / kolom tidak ada)."""
    kol = [f"{prefix}{i}" for i in range(len(bobot)) if f"{prefix}{i}" in df]
    if not kol:
        return pd.Series(float("nan"), index=df.index)
    n = df[kol].apply(pd.to_numeric, errors="coerce").fillna(0)
    w = pd.Series({f"{prefix}{i}": b for i, b in enumerate(bobot)})[kol]
    den = n.sum(axis=1)
    return (n.mul(w, axis=1).sum(axis=1) / den).where(den > 0).round(1)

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
                if nama == "4G_TA":
                    df["Average TA (m)"] = rata_ta(df, "L.RA.TA.UE.Index", TA4_BOBOT)
                elif nama == "5G_TA":
                    df["Average TA (m)"] = rata_ta(df, "N.RA.TA.UE.Index", TA5_BOBOT)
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


def ekspor(kpi_root, dari: str, sampai: str, site_cluster: dict[str, str], out_dir, peta: pd.DataFrame | None = None,
           log=print, pecah: bool = False) -> tuple[list[Path], pd.DataFrame]:
    """site_cluster = {Tower ID: cluster} (Submission Plan; '' → cluster siteref). F7-7 (user 14 Okt): DEFAULT satu
    workbook untuk semua site (kolom Cluster di tiap sheet); pecah=True → satu Excel per cluster (plan 13 Okt = 17 cluster
    untuk 21 site). → (berkas, tabel site tanpa data per sheet)."""
    if not site_cluster:
        raise DataTidakAda("daftar site kosong — muat Submission Plan atau isi daftar site di tab Tarik")
    cl_ref = {}
    if peta is not None and "cluster" in peta:
        cl_ref = peta.dropna(subset=["tower"]).drop_duplicates("tower").set_index("tower")["cluster"].to_dict()
    cl = {s: (c or cl_ref.get(s) or "Tanpa cluster") for s, c in site_cluster.items()}
    data = ambil(kpi_root, dari, sampai, list(cl), peta, log)
    if not data:
        raise DataTidakAda(f"arsip KPI belum punya data hygiene mentah untuk {dari}..{sampai} — jadwalkan template "
                           "4G_TA_Daily / 4G_ASM_Hourly / 5G_TA_Daily / 5G_RSSI_Hourly (+ 4G_KPI_Hourly_Core) dan "
                           "masukkan hasilnya lewat inbox")
    for nm, df in data.items():
        df.insert(1, "Cluster", df["Tower ID"].map(cl))
    tanpa = pd.DataFrame([{"Tower ID": s, "Cluster": c,
                           **{nm: ("ada" if nm in data and (data[nm]["Tower ID"] == s).any() else "tidak ada data")
                              for nm in lembar()}} for s, c in cl.items()])
    tanpa["Tanpa data"] = tanpa[list(lembar())].eq("tidak ada data").sum(axis=1)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    rentang = dari if dari == sampai else f"{dari}_{sampai}"
    files = []
    if not pecah:
        p = out_dir / f"Hygiene_Mentah_{rentang}.xlsx"
        n_cl = len(set(cl.values()))
        _tulis(p, data, tanpa[tanpa["Tanpa data"] > 0], f"{n_cl} cluster (kolom Cluster)", dari, sampai)
        n0 = int((tanpa["Tanpa data"] == len(lembar())).sum())
        log(f"hygiene mentah: {len(tanpa)} site / {n_cl} cluster, {sum(len(x) for x in data.values()):,} baris → {p.name}"
            + (f" · {n0} site tanpa data sama sekali" if n0 else ""))
        return [p], tanpa
    for c in sorted(set(cl.values())):
        p = out_dir / f"Hygiene_Mentah_{nama_berkas(c)}_{rentang}.xlsx"
        sh = {nm: df[df["Cluster"] == c] for nm, df in data.items()}
        t = tanpa[tanpa["Cluster"] == c]
        _tulis(p, sh, t[t["Tanpa data"] > 0], c, dari, sampai)
        files.append(p)
        n0 = int((t["Tanpa data"] == len(lembar())).sum())
        log(f"hygiene mentah {c}: {len(t)} site, {sum(len(x) for x in sh.values()):,} baris → {p.name}"
            + (f" · {n0} site tanpa data sama sekali" if n0 else ""))
    return files, tanpa


def _tulis(path: Path, sheets: dict[str, pd.DataFrame], tanpa: pd.DataFrame, cluster: str, dari: str, sampai: str):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head_fill, head_font = PatternFill("solid", fgColor="1F3864"), Font(name="Arial", bold=True, color="FFFFFF", size=10)
    wb = Workbook()
    wb.remove(wb.active)
    for nm in lembar():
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
                 ("Site", "hanya site di Submission Plan / daftar; cluster dari plan, cadangan siteref")) + tuple(CATATAN_TA):
        sm.append([a, b])
    sm.column_dimensions["A"].width, sm.column_dimensions["B"].width = 12, 120
    wb.save(path)
